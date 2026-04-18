import random
import re
import time
from dataclasses import dataclass
from pathlib import Path
from typing import Iterable, List

import pandas as pd
import requests
from lxml import etree
from requests.adapters import HTTPAdapter
import urllib3
from urllib3.util.retry import Retry

urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)


# ==========================================
# 1. 定义数据结构 (统一的配置模板)
# ==========================================
@dataclass
class SiteConfig:
    list_url: str
    base_url: str
    output_path: Path
    list_link_xpaths: List[str]
    title_xpaths: List[str]
    time_xpaths: List[str]
    content_xpaths: List[str]


@dataclass
class ArticleRecord:
    article_time: str
    title: str
    content: str
    url: str


BASE_DIR = Path(__file__).resolve().parent

# ==========================================
# 2. 核心配置字典：5个网页的参数集中管理
# ==========================================
SITE_DICT = {
    "头条新闻": SiteConfig(
        list_url="https://www.cs.com.cn/sylm/topnews/",
        base_url="https://www.cs.com.cn/",
        output_path=BASE_DIR / "result" / "中国证券报" / "首页" / "头条新闻.xlsx",
        list_link_xpaths=[
            '//div[@class="box11 space_r1"]//ul[@class="ch_type3_list some-list load-more"]//li[@class="item load-more__item"]//a/@href',
            '//ul[@class="ch_type3_list some-list load-more"]//a/@href',
            '//div[@class="box11 space_r1"]//a/@href',
            '//a[contains(@href, ".html") and not(contains(@href, "index"))]/@href'
        ],
        title_xpaths=['//article[@class="cont_article"]/header/h1//text()', '//h1//text()'],
        time_xpaths=['//article[@class="cont_article"]//time//text()', '//time//text()'],
        content_xpaths=[
            '//article[@class="cont_article"]/section//p//text()',
            '//section//p//text()',
            '//article[@class="cont_article"]//p//text()'
        ]
    ),

    "财经要闻": SiteConfig(
        list_url="https://cs.com.cn/xwzx/hg/",
        base_url="https://cs.com.cn/xwzx/hg/",
        output_path=BASE_DIR / "result" / "中国证券报" / "新闻" / "财经要闻.xlsx",
        list_link_xpaths=[
            '//div[@class="box11 space_r1"]//ul[@class="ch_type3_list some-list load-more"]//li[@class="item load-more__item"]//a/@href',
            '//ul[@class="ch_type3_list some-list load-more"]//a/@href',
            '//div[@class="box11 space_r1"]//a/@href',
            '//a[contains(@href, ".html") and not(contains(@href, "index"))]/@href'
        ],
        title_xpaths=['//article[@class="cont_article"]/header/h1//text()', '//h1//text()'],
        time_xpaths=['//article[@class="cont_article"]//time//text()', '//time//text()'],
        content_xpaths=[
            '//article[@class="cont_article"]/section//p//text()',
            '//section//p//text()',
            '//article[@class="cont_article"]//p//text()'
        ]
    ),

    "中证快讯": SiteConfig(
        list_url="https://www.cs.com.cn/sylm/jsbd/",
        base_url="https://www.cs.com.cn/",
        output_path=BASE_DIR / "result" / "中国证券报" / "首页" / "中证快讯.xlsx",
        list_link_xpaths=[
            '//ul[contains(@class, "list")]/li/a/@href',
            '//a[contains(@href, "/t20")]/@href',
            '//a[contains(@href, ".html") and not(contains(@href, "index"))]/@href'
        ],
        title_xpaths=['//article[@class="cont_article"]//h1//text()', '//h1//text()'],
        time_xpaths=['//article[@class="cont_article"]//time//text()', '//time//text()'],
        content_xpaths=[
            '//article[@class="cont_article"]//section//div[@class="Custom_UnionStyle"]//p//text()',
            '//div[@class="Custom_UnionStyle"]//p//text()',
            '//article[@class="cont_article"]//section//p//text()'
        ]
    ),

    "观点评论": SiteConfig(
        list_url="https://cs.com.cn/xwzx/jr/",
        base_url="https://cs.com.cn/xwzx/jr/",
        output_path=BASE_DIR / "result" / "中国证券报" / "新闻" / "观点评论.xlsx",
        list_link_xpaths=[
            '//div[@class="box11 space_r1"]//ul[@class="ch_type3_list some-list load-more"]//li[@class="item load-more__item"]//a/@href',
            '//ul[@class="ch_type3_list some-list load-more"]//a/@href',
            '//div[@class="box11 space_r1"]//a/@href',
            '//h1[text()="观点评论"]/following-sibling::ul//a/@href',
            '//a[contains(@href, ".html") and not(contains(@href, "index"))]/@href'
        ],
        title_xpaths=['//article[@class="cont_article"]/header/h1//text()', '//h1//text()'],
        time_xpaths=['//article[@class="cont_article"]/header//time//text()', '//time//text()'],
        content_xpaths=[
            '//article[@class="cont_article"]/section//span[@id="detailContent"]//p//text()',
            '//span[@id="detailContent"]//p//text()',
            '//article[@class="cont_article"]/section//p//text()'
        ]
    ),

    "民生消费": SiteConfig(
        list_url="https://cs.com.cn/xwzx/msxf/",
        base_url="https://cs.com.cn/xwzx/msxf/",
        output_path=BASE_DIR / "result" / "中国证券报" / "新闻" / "民生消费.xlsx",
        list_link_xpaths=[
            '//h1[text()="民生消费"]/following-sibling::ul[@class="ch_type3_list some-list load-more"]//li[@class="item load-more__item"]//a/@href',
            '//div[@class="box11 space_r1"]//ul[@class="ch_type3_list some-list load-more"]//a/@href',
            '//ul[@class="ch_type3_list some-list load-more"]//a/@href',
            '//a[contains(@href, ".html") and not(contains(@href, "index"))]/@href'
        ],
        title_xpaths=['//article[@class="cont_article"]/header/h1//text()', '//h1//text()'],
        time_xpaths=['//article[@class="cont_article"]/header//div[@class="artc_info"]//time//text()',
                     '//time//text()'],
        content_xpaths=[
            '//article[@class="cont_article"]//div[@class="Custom_UnionStyle"]//p//text()',
            '//div[@class="Custom_UnionStyle"]//p//text()',
            '//article[@class="cont_article"]//section//p//text()'
        ]
    ),
}

USER_AGENTS = [
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36",
    "Mozilla/5.0 (Macintosh; Intel Mac OS X 13_4) AppleWebKit/605.1.15 (KHTML, like Gecko) Version/17.0 Safari/605.1.15",
]


# ==========================================
# 3. 爬虫引擎核心逻辑
# ==========================================
def build_session() -> requests.Session:
    session = requests.Session()
    retry = Retry(
        total=3, connect=3, read=3, backoff_factor=0.8,
        status_forcelist=(429, 500, 502, 503, 504),
        allowed_methods=frozenset({"GET"}), raise_on_status=False,
    )
    adapter = HTTPAdapter(max_retries=retry)
    session.mount("http://", adapter)
    session.mount("https://", adapter)
    return session


def request_text(session: requests.Session, url: str, timeout: tuple[int, int] = (10, 30)) -> str:
    headers = {
        "User-Agent": random.choice(USER_AGENTS),
        "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,image/avif,image/webp,image/apng,*/*;q=0.8,application/signed-exchange;v=b3;q=0.7",
        "Accept-Language": "zh-CN,zh;q=0.9,en;q=0.8",
        "Connection": "keep-alive",
        "Upgrade-Insecure-Requests": "1",
    }
    try:
        response = session.get(url, headers=headers, timeout=timeout, verify=False)
        response.raise_for_status()
        response.encoding = response.apparent_encoding
        return response.text
    except requests.exceptions.HTTPError as e:
        print(f"\n  ❌ [底层错误] 服务器拒绝访问，状态码: {e.response.status_code}")
        raise
    except requests.exceptions.SSLError as e:
        print(f"\n  ❌ [底层错误] SSL 证书校验失败: {e}")
        raise
    except requests.exceptions.Timeout as e:
        print(f"\n  ❌ [底层错误] 请求超时: {e}")
        raise
    except Exception as e:
        print(f"\n  ❌ [底层错误] 未知网络异常: {e}")
        raise


def normalize_text(parts: Iterable[str]) -> str:
    text = "".join(parts).replace("\u3000", " ")
    return re.sub(r"\s+", " ", text).strip()


def clean_trs_editor_code(text: str) -> str:
    if not text: return text
    pattern = r"(?:\.?\s*TRS_Editor\s*(?:P\{\}|DIV\{\}|TD\{\}|TH\{\}|SPAN\{\}|FONT\{\}|UL\{\}|LI\{\}|A\{\})\s*)+"
    cleaned = re.sub(pattern, " ", text, flags=re.IGNORECASE)
    cleaned = re.sub(r"\.TRS_Editor.*?\}", " ", cleaned, flags=re.IGNORECASE)
    return re.sub(r"\s+", " ", cleaned).strip()


def build_processed_href(href: list[str], base_url: str) -> list[str]:
    processed_href = []
    base_url = base_url if base_url.endswith("/") else base_url + "/"
    for link in href:
        if not link: continue
        clean_link = link.lstrip("./")
        processed_href.append(clean_link if clean_link.startswith("http") else base_url + clean_link)
    return list(dict.fromkeys(processed_href))


def parse_list_links(html: str, config: SiteConfig) -> list[str]:
    tree = etree.HTML(html)
    if tree is None: return []
    for xp in config.list_link_xpaths:
        href = tree.xpath(xp)
        if href: break
    return build_processed_href(href, config.base_url)


def first_non_empty(tree: etree._Element, xpaths: list[str]) -> str:
    for xp in xpaths:
        values = tree.xpath(xp)
        cleaned = normalize_text(v for v in values if isinstance(v, str))
        if cleaned: return cleaned
    return ""


def parse_article(html: str, url: str, config: SiteConfig) -> ArticleRecord:
    tree = etree.HTML(html)
    if tree is None: return ArticleRecord("", "", "", url)
    title = first_non_empty(tree, config.title_xpaths)
    content = clean_trs_editor_code(first_non_empty(tree, config.content_xpaths))
    if title and content and not content.startswith(title):
        content = f"{title} {content}"
    return ArticleRecord(first_non_empty(tree, config.time_xpaths), title, content, url)


def crawl(task_name: str, config: SiteConfig) -> pd.DataFrame:
    session = build_session()
    start_time = time.time()

    print(f"\n🚀 [{task_name}] 开始抓取: {config.list_url}")

    seen_urls = set()
    old_df = pd.DataFrame()
    if config.output_path.exists():
        try:
            old_df = pd.read_excel(config.output_path)
            if 'url' in old_df.columns:
                seen_urls = set(old_df['url'].dropna().tolist())
                print(f"📦 发现历史文件，已加载 {len(seen_urls)} 条记录用于过滤重复请求。")
        except Exception as e:
            print(f"⚠️ 读取历史 Excel 失败 ({e})，本次将执行全量抓取。")

    try:
        list_html = request_text(session, config.list_url)
    except requests.RequestException as exc:
        raise RuntimeError(f"获取列表页失败: {config.list_url} | 详细原因: {exc}") from exc

    href = parse_list_links(list_html, config)
    if not href:
        print(f"[{task_name}] 未在列表页找到任何链接。")
        return old_df

    print(f"[{task_name}] 列表页共发现 {len(href)} 条链接. 开始比对历史记录...")
    records: list[ArticleRecord] = []

    new_urls_to_crawl = []
    for idx, article_url in enumerate(href, start=1):
        if article_url in seen_urls:
            print(f"  [{idx}/{len(href)}] ⏭️ 跳过 | 已存在于本地数据: {article_url}")
            continue
        new_urls_to_crawl.append((idx, article_url))

    print(f"[{task_name}] 需要抓取的新文章数量: {len(new_urls_to_crawl)}")

    for current_count, (orig_idx, article_url) in enumerate(new_urls_to_crawl, start=1):
        try:
            article_html = request_text(session, article_url)
            record = parse_article(article_html, article_url, config)
            records.append(record)
            print(
                f"  [{orig_idx}/{len(href)}] ✅ 新增 ({current_count}/{len(new_urls_to_crawl)}) | title_len={len(record.title)}")
        except requests.RequestException as exc:
            print(f"  [{orig_idx}/{len(href)}] ❌ 失败 | {article_url} | {exc}")

        time.sleep(random.uniform(0.3, 1.0))

    # ================= 修改点在这里 =================
    # 彻底退回你原版代码的数据格式构建方式，确保表头名称和列顺序绝对一致
    new_df = pd.DataFrame(
        {
            "time": [r.article_time for r in records],
            "title": [r.title for r in records],
            "content": [r.content for r in records],
            "url": [r.url for r in records],
        }
    )
    # ================================================

    if not config.output_path.parent.exists():
        config.output_path.parent.mkdir(parents=True, exist_ok=True)

    final_df = old_df
    if not new_df.empty:
        if not old_df.empty:
            # 将新老数据拼接
            final_df = pd.concat([old_df, new_df], ignore_index=True)
            # 兜底去重
            final_df.drop_duplicates(subset=['url'], keep='last', inplace=True)
        else:
            final_df = new_df

        final_df.to_excel(config.output_path, index=False)
        print(f"✅ [{task_name}] 更新完成！本次新增 {len(new_df)} 条，Excel 总计 {len(final_df)} 条。")
    else:
        print(f"✅ [{task_name}] 任务完成！本次没有发现需要抓取的新文章。")

    print(f"⏱️ [{task_name}] 耗时: {time.time() - start_time:.2f}s")
    return final_df


# ==========================================
# 4. 运行控制区
# ==========================================
if __name__ == "__main__":

    # 可选值: "头条新闻", "财经要闻", "中证快讯", "观点评论", "民生消费" 或是 "all"
    RUN_KEY = "all"

    print("=" * 50)
    print(" 🕷️ 欢迎使用中国证券报通用增量爬虫系统")
    print("=" * 50)

    if RUN_KEY == "all":
        for key, config in SITE_DICT.items():
            try:
                crawl(key, config)
            except Exception as e:
                print(f"❌ [{key}] 抓取过程中发生错误: {e}")
            print("-" * 50)
    elif RUN_KEY in SITE_DICT:
        crawl(RUN_KEY, SITE_DICT[RUN_KEY])
    else:
        print(f"❌ 错误: 字典中没有找到键名为 '{RUN_KEY}' 的配置。")
