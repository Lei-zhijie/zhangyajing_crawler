import os
import re
import time
import threading
from concurrent.futures import ThreadPoolExecutor, as_completed
from typing import Dict, List
from pathlib import Path

import pandas as pd
import requests
from lxml import etree


# =========================
# 全局常量
# =========================
PC_BASE_URL = "https://www.21jingji.com"
MOBILE_BASE_URL = "https://m.21jingji.com"
TOKEN_URL = f"{MOBILE_BASE_URL}/reader/cbhChannelAuth"

CRAWLER_ROOT = Path(__file__).resolve().parents[2]
OUTPUT_DIR = CRAWLER_ROOT / "result" / "21经济网"
OUTPUT_FILE = OUTPUT_DIR / "21世纪经济报道.xlsx"

# 频道配置（路径, 名称）
ALL_CHANNELS = [
    ("/channel/politics", "宏观"),
    ("/channel/business", "公司"),
    ("/channel/finance", "金融"),
    ("/channel/capital", "证券"),
    ("/channel/global", "全球"),
    ("/channel/opinion", "观点"),
    ("/channel/auto", "汽车"),
    ("/channel/healthnews", "新健康"),
    ("/channel/life", "人文"),
    ("/channel/entrepreneur", "创投"),
    ("/channel/thinktank", "智库"),
    ("/channel/GHM_GreaterBay", "大湾区"),
    ("/channel/BandR", "一带一路"),
    ("/channel/cultureTravel", "文旅"),
    ("/channel/financing", "理财"),
    ("/channel/Intelligence", "投资通"),
    ("/channel/21tv", "21视频"),
    ("/channel/live", "直播"),
]

# 按你原脚本保留 Cookie（如过期可替换）
COOKIE = (
    "cki=1773977320000.167; "
    "UM_distinctid=19d0949bdc0e37-00c656c86650a68-26061f51-144000-19d0949bdc162; "
    "Hm_lvt_ab984c6961d35319708c19c75e093eee=1774152354,1774341248,1774357832,1774520728; "
    "HMACCOUNT=C395DA6134B8A667; "
    "Hm_lpvt_ab984c6961d35319708c19c75e093eee=1774525341; "
    "CNZZDATA1281224897=1227342723-1773977321-https%253A%252F%252Fwww.baidu.com%252F%7C1774525350"
)

BASE_HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
        "(KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36"
    ),
    "Content-Type": "application/json",
}

ARTICLE_HEADERS = {
    "User-Agent": BASE_HEADERS["User-Agent"],
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,image/avif,image/webp,*/*;q=0.8",
    "Accept-Language": "zh-CN,zh;q=0.9,en;q=0.8",
    "Accept-Encoding": "gzip, deflate, br",
    "Connection": "keep-alive",
    "Upgrade-Insecure-Requests": "1",
    "Cookie": COOKIE,
}

print_lock = threading.Lock()


# =========================
# 工具函数
# =========================
def safe_print(msg: str) -> None:
    with print_lock:
        print(msg)


def sanitize_sheet_name(name: str) -> str:
    """清理 Excel Sheet 名称（非法字符+31长度限制）"""
    illegal_chars = r'[\\/:*?"<>|]'
    sanitized = re.sub(illegal_chars, "_", name)
    return sanitized[:31] if len(sanitized) > 31 else sanitized


def clean_content(raw_text) -> str:
    """
    实时内存清洗：提取自 clean_content_optimized_v2
    目标：移除 xgplayer/CSS/JS 污染与多余分号残留
    """
    if pd.isna(raw_text):
        return ""

    content_str = str(raw_text)

    # 1) 优先移除播放器相关大段污染代码
    start_marker = ".xgplayer-skin-default"
    start_idx = content_str.find(start_marker)
    if start_idx != -1:
        end_markers = [
            "window.onload",
            "21世纪经济报道",
            "南方财经",
            "记者",
            "报道",
            "http://",
            "https://",
        ]
        end_idx = len(content_str)
        for marker in end_markers:
            marker_idx = content_str.find(marker, start_idx + len(start_marker))
            if marker_idx != -1 and marker_idx < end_idx:
                end_idx = marker_idx
        content_str = content_str[:start_idx] + content_str[end_idx:]

    # 2) 清理残留 CSS
    css_patterns = [
        r"\.[a-zA-Z0-9\-]+\s*\{\s*[^\}]+\}",
        r"\#[a-zA-Z0-9\-]+\s*\{\s*[^\}]+\}",
        r"[a-zA-Z0-9\-]+\s*\{\s*[^\}]+\}",
    ]
    for pattern in css_patterns:
        content_str = re.sub(pattern, "", content_str, flags=re.DOTALL)

    # 3) 清理残留 JS
    js_patterns = [
        r"window\.onload\s*=\s*function\s*\([^\}]*\}",
        r"var\s+yDiv\s*=\s*document\.getElementById\([^\)]*\);",
        r"let\s+player\s*=\s*new\s+Player\s*\([^\)]*\);",
    ]
    for pattern in js_patterns:
        content_str = re.sub(pattern, "", content_str, flags=re.DOTALL)

    # 4) 分号残留清理
    content_str = re.sub(r"^[\;\s]+", "", content_str)
    content_str = re.sub(r"\;+", "", content_str)
    content_str = re.sub(r"\s+\;\s+", " ", content_str)

    # 5) 空白归一
    content_str = re.sub(r"\s+", " ", content_str).strip()

    return content_str


# =========================
# 抓取核心
# =========================
def get_token(channel_name: str) -> str:
    """获取移动端接口 token，保留原有预热+POST 逻辑"""
    headers = BASE_HEADERS.copy()
    headers["Cookie"] = COOKIE

    try:
        requests.get(MOBILE_BASE_URL, headers=headers, timeout=10)
        response = requests.post(TOKEN_URL, headers=headers, timeout=10)
        if response.status_code == 200:
            token_data = response.json()
            if token_data.get("status") == 1:
                return token_data.get("token", "")
    except Exception as e:
        safe_print(f"[{channel_name}] 获取 token 失败: {e}")

    return ""


def crawl_channel_links(channel_path: str, channel_name: str, max_pages: int = 10) -> List[str]:
    """
    抓取单频道链接：PC 首页 + 移动端分页
    保留：连续失败跳出、token 刷新、sleep 节奏
    """
    channel_links: List[str] = []
    consecutive_failures = 0
    max_consecutive_failures = 2

    # 1) PC 首页链接
    safe_print(f"\n===== [{channel_name}] 开始抓取 PC 首页 =====")
    try:
        pc_index_url = f"{PC_BASE_URL}{channel_path}/"
        response = requests.get(pc_index_url, headers=BASE_HEADERS, timeout=15)
        response.encoding = "utf-8"
        tree = etree.HTML(response.text)
        initial_links = tree.xpath('//div[@class="news"]/a/@href')

        for link in initial_links:
            full_link = f"{PC_BASE_URL}{link}" if link.startswith("/") else link
            if full_link and full_link not in channel_links:
                channel_links.append(full_link)

        safe_print(f"[{channel_name}] PC 首页提取 {len(initial_links)} 条")
    except Exception as e:
        safe_print(f"[{channel_name}] PC 首页抓取失败: {e}")

    # 2) 移动端分页补充
    safe_print(f"\n===== [{channel_name}] 开始抓取移动端分页 =====")
    token = get_token(channel_name)
    page = 2
    has_more = True
    mobile_channel_url = f"{MOBILE_BASE_URL}{channel_path}"

    while has_more and page <= max_pages and consecutive_failures < max_consecutive_failures:
        try:
            time.sleep(3)
            url = f"{mobile_channel_url}?page={page}&type=json"
            headers = BASE_HEADERS.copy()
            if token:
                headers["Authorization"] = token

            response = requests.post(url, headers=headers, timeout=10)
            response_text = response.text.strip()
            if not response_text:
                safe_print(f"[{channel_name}] 第 {page} 页响应为空")
                consecutive_failures += 1
                page += 1
                continue

            try:
                data = response.json()
            except ValueError as json_err:
                safe_print(f"[{channel_name}] 第 {page} 页非 JSON: {json_err}, 内容预览: {response_text[:100]}")
                consecutive_failures += 1
                page += 1
                continue

            if not data:
                has_more = False
                break

            page_links = []
            for article in data:
                article_url = article.get("url", "")
                if article_url:
                    article_url = article_url.replace(
                        "https://m.21jingji.com/article/", "https://www.21jingji.com/article/"
                    )
                    article_url = article_url.replace(
                        "http://m.21jingji.com/article/", "https://www.21jingji.com/article/"
                    )
                    page_links.append(article_url)

            new_links = [link for link in page_links if link not in channel_links]
            channel_links.extend(new_links)
            safe_print(f"[{channel_name}] 第 {page} 页新增 {len(new_links)} 条")

            page += 1
            consecutive_failures = 0

        except Exception as e:
            safe_print(f"[{channel_name}] 第 {page} 页抓取失败: {e}")
            consecutive_failures += 1
            page += 1

            if token and consecutive_failures <= max_consecutive_failures:
                safe_print(f"[{channel_name}] 尝试刷新 token...")
                token = get_token(channel_name)

    safe_print(f"[{channel_name}] 链接抓取完成，共 {len(channel_links)} 条唯一链接")
    return channel_links


def crawl_single_article(link: str) -> Dict[str, str]:
    """抓取单篇文章详情，并在内存中实时清洗正文"""
    try:
        time.sleep(3)

        max_retry = 2
        response = None
        for retry in range(max_retry):
            try:
                response = requests.get(link, headers=ARTICLE_HEADERS, timeout=15)
                response.raise_for_status()
                break
            except requests.exceptions.RequestException as e:
                if retry == max_retry - 1:
                    raise
                safe_print(f"[文章] {link} 重试 {retry + 1}/{max_retry}: {e}")
                time.sleep(1)

        if response is None:
            raise RuntimeError("请求未返回有效响应")

        response.encoding = "utf-8"
        tree = etree.HTML(response.text)

        title = tree.xpath('//div[@class="main"]/h1/text()') or tree.xpath("//h1/text()")
        title = title[0].strip() if title else "无标题"

        publish_time = tree.xpath('//div[@class="main"]/h6/text()') or tree.xpath('//div[@class="article-time"]/text()')
        if publish_time:
            publish_time = publish_time[0].strip().split("&nbsp;")[0].strip()
        else:
            publish_time = "无时间"

        content_nodes = tree.xpath('//div[@class="content"]//text()') or tree.xpath('//div[@class="article-content"]//text()')
        raw_content = "".join([text.strip() for text in content_nodes if text and text.strip()]) if content_nodes else "无正文"
        cleaned_content = clean_content(raw_content)

        return {
            "链接": link,
            "标题": title,
            "发布时间": publish_time,
            "正文": cleaned_content,
        }

    except Exception as e:
        return {
            "链接": link,
            "标题": "抓取异常",
            "发布时间": "抓取异常",
            "正文": f"异常信息: {str(e)}",
        }


def crawl_channel_articles_multithread(channel_name: str, links: List[str], max_workers: int = 5) -> List[Dict[str, str]]:
    """单频道文章详情并发抓取"""
    if not links:
        return []

    safe_print(f"\n开始抓取 [{channel_name}] 详情，共 {len(links)} 篇，线程数={max_workers}")
    results: List[Dict[str, str]] = []

    with ThreadPoolExecutor(max_workers=max_workers) as executor:
        future_to_link = {executor.submit(crawl_single_article, link): link for link in links}

        completed = 0
        for future in as_completed(future_to_link):
            link = future_to_link[future]
            completed += 1
            try:
                article_info = future.result()
                results.append(article_info)
                safe_print(f"[{channel_name}] 进度 {completed}/{len(links)}: {article_info.get('标题', '无标题')}")
            except Exception as e:
                safe_print(f"[{channel_name}] 进度 {completed}/{len(links)}: 失败 {link} -> {e}")
                results.append(
                    {
                        "链接": link,
                        "标题": "抓取异常",
                        "发布时间": "抓取异常",
                        "正文": f"异常信息: {str(e)}",
                    }
                )

    return results


def crawl_all_channels_links(max_pages_per_channel: int = 10) -> Dict[str, List[str]]:
    """抓取所有频道链接"""
    all_channels_data: Dict[str, List[str]] = {}

    safe_print("===== 开始抓取所有频道链接 =====")
    for channel_path, channel_name in ALL_CHANNELS:
        try:
            links = crawl_channel_links(channel_path, channel_name, max_pages_per_channel)
            all_channels_data[channel_name] = links
        except Exception as e:
            safe_print(f"[{channel_name}] 频道抓取异常: {e}")
            all_channels_data[channel_name] = []

    total_links = sum(len(v) for v in all_channels_data.values())
    safe_print(f"===== 频道链接抓取完成: 频道数={len(all_channels_data)}, 总链接数={total_links} =====")
    return all_channels_data


# =========================
# 保存结果
# =========================
def save_results_to_excel(all_results: Dict[str, List[Dict[str, str]]], output_file: str = OUTPUT_FILE) -> None:
    """按频道写入多 Sheet Excel"""
    os.makedirs(os.path.dirname(output_file), exist_ok=True)

    # 文件占用处理
    max_delete_retry = 3
    delete_retry = 0
    while os.path.exists(output_file) and delete_retry < max_delete_retry:
        try:
            os.remove(output_file)
            safe_print(f"[保存] 已删除旧文件: {output_file}")
            break
        except PermissionError:
            delete_retry += 1
            safe_print(f"[保存] 文件被占用，重试删除 ({delete_retry}/{max_delete_retry})...")
            time.sleep(1)

    if os.path.exists(output_file):
        raise RuntimeError(f"[保存] 文件仍被占用，无法删除: {output_file}")

    with pd.ExcelWriter(output_file, engine="openpyxl") as writer:
        for channel_name, article_list in all_results.items():
            if not article_list:
                safe_print(f"[保存] {channel_name} 无有效数据，跳过")
                continue

            rows = []
            for article in article_list:
                row = {
                    "链接": article.get("链接", "") or "",
                    "标题": article.get("标题", "") or "",
                    "发布时间": article.get("发布时间", "") or "",
                    "正文": article.get("正文", "") or "",
                }
                rows.append(row)

            sheet_name = sanitize_sheet_name(channel_name)
            pd.DataFrame(rows).to_excel(writer, sheet_name=sheet_name, index=False)
            safe_print(f"[保存] {channel_name} -> Sheet[{sheet_name}] 写入 {len(rows)} 条")

    safe_print(f"\n✅ 全部结果已保存到: {os.path.abspath(output_file)}")


# =========================
# 主流程
# =========================
def main() -> None:
    safe_print("===== 21世纪经济报道爬虫启动 =====")

    # 1) 抓取频道链接
    max_pages = 10
    all_channel_links = crawl_all_channels_links(max_pages_per_channel=max_pages)
    if not all_channel_links:
        safe_print("未抓取到任何频道链接，程序结束")
        return

    # 2) 并发抓取详情（频道内并发，频道间串行）
    all_channel_articles: Dict[str, List[Dict[str, str]]] = {}
    for channel_name, links in all_channel_links.items():
        time.sleep(3)
        if not links:
            safe_print(f"[{channel_name}] 无链接，跳过详情抓取")
            all_channel_articles[channel_name] = []
            continue

        articles = crawl_channel_articles_multithread(channel_name, links, max_workers=5)
        all_channel_articles[channel_name] = articles

    # 3) 保存结果
    save_results_to_excel(all_channel_articles, output_file=OUTPUT_FILE)

    safe_print("===== 全部任务完成 =====")


if __name__ == "__main__":
    main()


