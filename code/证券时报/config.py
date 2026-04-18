from pathlib import Path
from urllib.parse import quote

# ==========================================
# 鈿欙笍 鍏ㄥ眬鍙橀噺涓庤姹傚ご閰嶇疆
# ==========================================
BASE_DOMAIN = "https://www.stcn.com"
CRAWLER_ROOT = Path(__file__).resolve().parents[2]
RESULT_ROOT = CRAWLER_ROOT / "result" / "证券时报"

def result_path(relative_path: str) -> Path:
    return RESULT_ROOT / Path(relative_path)

USER_AGENTS = [
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36",
    "Mozilla/5.0 (Macintosh; Intel Mac OS X 13_4) AppleWebKit/605.1.15 (KHTML, like Gecko) Version/17.0 Safari/605.1.15",
    "Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/123.0.0.0 Safari/537.36",
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/122.0.0.0 Safari/537.36",
    "Mozilla/5.0 (Macintosh; Intel Mac OS X 14_3) AppleWebKit/605.1.15 (KHTML, like Gecko) Version/17.3 Safari/605.1.15",
]

# ==========================================
# 馃椇锔?浠诲姟璋冨害涓績锛氬ぇ妯″潡涓嬭緰鐨勫瓙棰戦亾
# ==========================================
KEYWORD_RULES = {
    "姹囩巼": {"uncertainty": 3},
    "璐у竵鏀跨瓥": {"uncertainty": 3},
    "闄嶆伅": {"uncertainty": 3},
    "缇庤仈鍌?: {"uncertainty": 3},
    "娆ф床澶": {"uncertainty": 3},
    "CPI": {"uncertainty": 3},
    "绐佸彂娑堟伅": {"uncertainty": 3},
    "姹囩巼娉㈠姩": {"uncertainty": 1},
    "鏀跨瓥鏂瑰悜": {"uncertainty": 1, "filename": "鏀跨瓥椋庨櫓"},
    "鍦扮紭鏀挎不": {"uncertainty": 3},
    "鍥介檯鏀舵敮": {"uncertainty": 3},
    # 鏂板 7 涓叧閿瘝锛堝潎 uncertainty=3锛?    "璐告槗浜嬩欢": {"uncertainty": 3},
    "缇庡厓鎸囨暟": {"uncertainty": 3},
    "瀹芥澗": {"uncertainty": 3},
    "绱х缉": {"uncertainty": 3},
    "棰勬湡": {"uncertainty": 3},
    "姝ｉ潰": {"uncertainty": 3},
    "璐熼潰": {"uncertainty": 3},
}

TARGET_KEYWORDS = list(KEYWORD_RULES.keys())

MODULE_MAP = {
    "蹇": ["蹇", "鍔ㄦ€?],
    "鏂伴椈": ["瑕侀椈", "閲戣瀺", "璇勮-璇勮", "璇勮-涓撴爮", "浜х粡-浜х粡", "浜х粡-琛屼笟", "浜х粡-姹借溅", "婊氬姩"],
    "鑲″競": ["鑲″競澶х洏", "鑲″競涓€瑙?, "鐙瑙ｈ"],
    "娓編鑲?: ["娓編鑲?],
    "鏁版嵁": ["鏁版嵁璧勮"],
    "鍏抽敭璇?: TARGET_KEYWORDS,
}

# ==========================================
# 馃梽锔?瑙勫垯妯℃澘
# ==========================================
COMMON_TITLE_XPATHS = [
    '//div[@class="detail-title"]/h1//text()',
    "//h1//text()",
    '//div[@class="detail-title"]//text()',
    "//title//text()",
]
COMMON_TIME_XPATHS = [
    '//div[@class="detail-info"]//span[contains(text(), "2026")]//text()',
    '//span[contains(@class, "time")]//text()',
    '//span[contains(text(), "-")]//text()',
]
COMMON_CONTENT_XPATHS = [
    '//div[@class="detail-content-wrapper"]//p//text()',
    '//div[@class="detail-content"]//p//text()',
    '//div[contains(@class, "content")]//p//text()',
]
COMMON_LIST_LINK_XPATHS = ['//a[contains(@href, "/article/detail/")]', '//a[contains(@href, "/article/")]']

BASE_COMMON_SECTION_CONFIG = {
    "is_html_list": True,
    "title_xpaths": COMMON_TITLE_XPATHS,
    "time_xpaths": COMMON_TIME_XPATHS,
    "content_xpaths": COMMON_CONTENT_XPATHS,
}


def make_common_section_config(api_url: str, output_path: str) -> dict:
    return {
        **BASE_COMMON_SECTION_CONFIG,
        "api_url": api_url,
        "output_path": result_path(output_path),
    }


def make_keyword_config(keyword: str, uncertainty: int = 3, filename: str | None = None) -> dict:
    encoded_kw = quote(keyword)
    output_name = filename or keyword
    return {
        "api_url": f"https://www.stcn.com/article/search_data.html?keyword={encoded_kw}&uncertainty={uncertainty}&sorter=time",
        "output_path": result_path(rf"鍏抽敭璇峔{output_name}.xlsx"),
        "is_html_list": True,
        "pagination_mode": "page_time_only",
        "list_link_xpaths": COMMON_LIST_LINK_XPATHS,
        "title_xpaths": COMMON_TITLE_XPATHS,
        "time_xpaths": COMMON_TIME_XPATHS,
        "content_xpaths": COMMON_CONTENT_XPATHS,
    }


SPIDER_CONFIG = {
    # --- 蹇妯″潡锛堜繚鐣欎笓灞?XPath 涓庡垎椤佃涓猴級---
    "蹇": {
        "api_url": "https://www.stcn.com/article/list.html?type=kx",
        "output_path": result_path(r"蹇\蹇.xlsx"),
        "is_html_list": False,
        "pagination_mode": "page_time_only",
        "title_xpaths": ['//div[@class="column-810 l"]//div[@class="detail-title"]//text()', '//div[@class="detail-title"]//text()'],
        "time_xpaths": [
            '//div[@class="detail-info"]/span[3]//text()',
            '//div[@class="detail-info"]//text()',
            '//div[@class="detail-info"]/span[contains(text(), "-")]//text()',
        ],
        "content_xpaths": [
            '//div[@class="detail-content-wrapper"]//div[@class="detail-content"]//p//text()',
            '//div[@class="detail-content"]//p//text()',
            '//div[@class="detail-content-wrapper"]//div//p//text()',
        ],
    },
    "鍔ㄦ€?: {
        "api_url": "https://www.stcn.com/article/list.html?type=dt",
        "output_path": result_path(r"蹇\鍔ㄦ€?xlsx"),
        "is_html_list": True,
        "title_xpaths": ['//div[@class="column-810 l"]//div[@class="detail-title"]//text()', '//div[@class="detail-title"]//text()'],
        "time_xpaths": [
            '//div[@class="detail-info"]/span[3]//text()',
            '//div[@class="detail-info"]//text()',
            '//div[@class="detail-info"]/span[contains(text(), "-")]//text()',
        ],
        "content_xpaths": [
            '//div[@class="detail-content-wrapper"]//div[@class="detail-content"]//p//text()',
            '//div[@class="detail-content"]//p//text()',
            '//div[@class="detail-content-wrapper"]//div//p//text()',
        ],
    },
}

# --- 甯歌妯″潡锛堟壒閲忕敓鎴愶紝鍘绘帀閲嶅妯℃澘锛?--
COMMON_SECTIONS = {
    # 鏂伴椈
    "瑕侀椈": ("https://www.stcn.com/article/list.html?type=yw", r"鏂伴椈\瑕侀椈.xlsx"),
    "閲戣瀺": ("https://www.stcn.com/article/list.html?type=finance", r"鏂伴椈\閲戣瀺.xlsx"),
    "璇勮-璇勮": ("https://www.stcn.com/article/list.html?type=comment", r"鏂伴椈\璇勮-璇勮.xlsx"),
    "璇勮-涓撴爮": ("https://www.stcn.com/article/list.html?type=zl", r"鏂伴椈\璇勮-涓撴爮.xlsx"),
    "浜х粡-浜х粡": ("https://www.stcn.com/article/list.html?type=cj", r"鏂伴椈\浜х粡-浜х粡.xlsx"),
    "浜х粡-琛屼笟": ("https://www.stcn.com/article/list.html?type=cjhy", r"鏂伴椈\浜х粡-琛屼笟.xlsx"),
    "浜х粡-姹借溅": ("https://www.stcn.com/article/list.html?type=cjqc", r"鏂伴椈\浜х粡-姹借溅.xlsx"),
    "婊氬姩": ("https://www.stcn.com/article/list.html?type=gd", r"鏂伴椈\婊氬姩.xlsx"),
    # 鑲″競
    "鑲″競澶х洏": ("https://www.stcn.com/article/list.html?type=gs", r"鑲″競\鑲″競.xlsx"),
    "鑲″競涓€瑙?: ("https://www.stcn.com/article/list.html?type=gsyl", r"鑲″競\鑲″競涓€瑙?xlsx"),
    "鐙瑙ｈ": ("https://www.stcn.com/article/list.html?type=djjd", r"鑲″競\鐙瑙ｈ.xlsx"),
    # 鍏朵粬
    "娓編鑲?: ("https://www.stcn.com/article/gmg.html", r"娓編鑲娓編鑲?xlsx"),
    "鏁版嵁璧勮": ("https://www.stcn.com/article/list.html?type=djsj", r"鏁版嵁\鏁版嵁璧勮.xlsx"),
}

SPIDER_CONFIG.update(
    {
        section_name: make_common_section_config(api_url=meta[0], output_path=meta[1])
        for section_name, meta in COMMON_SECTIONS.items()
    }
)

# --- 鍏抽敭璇嶆ā鍧楋紙涓€璇嶄竴鏂囦欢锛岀粷瀵归殧绂伙級---
SPIDER_CONFIG.update(
    {
        keyword: make_keyword_config(
            keyword=keyword,
            uncertainty=rule.get("uncertainty", 3),
            filename=rule.get("filename"),
        )
        for keyword, rule in KEYWORD_RULES.items()
    }
)


