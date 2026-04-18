import os
import random
import time
import requests
import pandas as pd
from lxml import etree
from fake_useragent import UserAgent
from pathlib import Path

# ==========================================
# 1. 鐖櫕閰嶇疆鍖?(鎸夐渶娣诲姞鏇村缃戠珯)
# ==========================================
SITES_CONFIG = [
    {
        "site_name": "鏂伴椈",  # 杩欎釜鍚嶅瓧灏嗕綔涓?Excel 鐨?Sheet 鍚?
        "list_url": "https://www.yicai.com/news/",
        "base_url": "https://www.yicai.com",
        "xpaths": {
            "list_links": [
                '//div[contains(@class, "news-list")]//div[contains(@class, "m-content")]//a/@href',
                '//a[@target="_blank"]/@href',
                '//div[contains(@class, "g-doc")]//h3/a/@href',
                '//a[contains(@href, ".html") and not(contains(@href, "index"))]/@href'
            ],
            "title": [
                '//div[contains(@class, "title")]//h1//text()',
                '//h1//text()'
            ],
            "time": [
                '//em[contains(@class, "fashot")]//text()',
                '//span[contains(text(), "鍒嗛挓鍓?) or contains(text(), "灏忔椂鍓?) or contains(text(), "-")]//text()',
                '//time//text()'
            ],
            "content": [
                 # 1. 绮惧噯鍖归厤锛氭鏂囨牳蹇冨鍣紙multi-text锛夊唴鐨勬钀斤紝100%鍛戒腑绾鏂?
                '//div[@class="m-txt"]//div[@id="multi-text"]//p//text()',
                # 2. 澶囩敤1锛氱畝鍖栧尮閰嶏紝鐩存帴鍙栨鏂囧鍣╩-txt涓嬫墍鏈夋钀?
                '//div[@class="m-txt"]//p//text()',
                # 3. 澶囩敤2锛氭ā绯婂尮閰嶏紝鍏煎class灞炴€ц交寰彉鍔?
                '//div[contains(@class, "m-txt")]//p//text()',
                # 4. 鍏滃簳鍖归厤锛氶€氳繃鍞竴id瀹氫綅姝ｆ枃瀹瑰櫒锛岀ǔ瀹氭€ф媺婊?
                '//div[@id="multi-text"]//p//text()'
            ]
        }
    }
    # 濡傛灉鏈夊叾浠栫綉绔欙紝鐩存帴鍦ㄨ繖閲屾柊澧炲瓧鍏稿嵆鍙紝渚嬪锛?
    # { "site_name": "涓婅瘉璧勮", "list_url": "...", ... }
]

CRAWLER_ROOT = Path(__file__).resolve().parents[2]
OUTPUT_PATH = CRAWLER_ROOT / "result" / "第一财经" / "第一财经.xlsx"


# ==========================================
# 2. 鏍稿績鍔熻兘鍑芥暟
# ==========================================

def get_html_tree(url, ua, max_retries=2):
    """閫氱敤璇锋眰鍑芥暟锛屽甫鏈夐噸璇曟満鍒?""
    for attempt in range(max_retries):
        try:
            headers = {'User-Agent': ua.random}
            response = requests.get(url, headers=headers, timeout=10)
            if response.status_code == 200:
                response.encoding = response.apparent_encoding
                return etree.HTML(response.text)
            else:
                print(f"璇锋眰 {url} - 鐘舵€佺爜: {response.status_code}")
        except Exception as e:
            print(f"绗?{attempt + 1} 娆¤姹傚け璐? {str(e)}")
            time.sleep(random.randint(2, 5))
    return None


def extract_elements(tree, xpath_list, is_list=False):
    """
    鎸夐『搴忓皾璇?XPath 鍒楄〃锛屼竴鏃︽垚鍔熸彁鍙栧嵆杩斿洖銆?
    is_list=True 鐢ㄤ簬鎻愬彇閾炬帴鍒楄〃锛孎alse 鐢ㄤ簬鎻愬彇鎷兼帴鐨勬枃鏈€?
    """
    for xpath in xpath_list:
        result = tree.xpath(xpath)
        if result:
            if is_list:
                return result
            else:
                # 灏嗘彁鍙栧埌鐨勬枃鏈垪琛ㄦ竻娲楀苟鎷兼帴鎴愬畬鏁村瓧绗︿覆
                cleaned_texts = [str(text).replace('\t', '').replace('\r', '').replace('\n', '').strip() for text in
                                 result]
                return "".join([t for t in cleaned_texts if t])
    return [] if is_list else ""


def load_existing_excel(filepath):
    """璇诲彇宸叉湁鐨?Excel 鏂囦欢锛岃繑鍥炲寘鍚墍鏈?sheet 鏁版嵁鐨勫瓧鍏搞€傝嫢涓嶅瓨鍦ㄥ垯杩斿洖绌哄瓧鍏搞€?""
    if not os.path.exists(filepath):
        return {}
    try:
        return pd.read_excel(filepath, sheet_name=None)
    except Exception as e:
        print(f"璇诲彇鍘嗗彶 Excel 澶辫触: {e}")
        return {}


def save_to_excel_multi_sheet(filepath, all_sheets_data):
    """灏嗗寘鍚涓?sheet 鏁版嵁鐨勫瓧鍏镐繚瀛樺埌 Excel 涓?""
    # 纭繚鐩爣鏂囦欢澶瑰瓨鍦?
    os.makedirs(os.path.dirname(filepath), exist_ok=True)

    try:
        # 浣跨敤 openpyxl 寮曟搸浠ユ敮鎸佸 sheet 鍐欏叆
        with pd.ExcelWriter(filepath, engine='openpyxl') as writer:
            for sheet_name, df in all_sheets_data.items():
                if not df.empty:
                    df.to_excel(writer, sheet_name=sheet_name, index=False)
        print(f"\n[+] 鏁版嵁鎴愬姛淇濆瓨鑷? {filepath}")
    except Exception as e:
        print(f"[-] 淇濆瓨 Excel 澶辫触: {e}")


# ==========================================
# 3. 涓荤▼搴忛€昏緫
# ==========================================

def main():
    start_time = time.time()
    ua = UserAgent()

    # 1. 鍔犺浇鏈湴宸叉湁鐨?Excel 鏁版嵁
    all_sheets_data = load_existing_excel(OUTPUT_PATH)

    # 2. 閬嶅巻閰嶇疆涓殑鎵€鏈夌綉绔欒繘琛屾姄鍙?
    for config in SITES_CONFIG:
        site_name = config["site_name"]
        print("\033[5;32;47m" + f"================ 寮€濮嬮噰闆? {site_name} ================" + "\033[0m")

        # 鑾峰彇璇?sheet 鐨勫巻鍙叉暟鎹敤浜庡幓閲?
        existing_df = all_sheets_data.get(site_name, pd.DataFrame())
        existing_titles = set()
        if not existing_df.empty and '鏍囬' in existing_df.columns:
            existing_titles = set(existing_df['鏍囬'].dropna().astype(str).str.strip())
            print(f"[{site_name}] 璇诲彇鍒?{len(existing_titles)} 鏉″巻鍙茶褰曪紝鎵ц澧為噺鍘婚噸鎶撳彇...")
        else:
            print(f"[{site_name}] 鏃犲巻鍙叉暟鎹紝鎵ц棣栨鍏ㄩ噺鎶撳彇...")

        # 璇锋眰鍒楄〃椤?
        tree = get_html_tree(config["list_url"], ua)
        if tree is None:
            print(f"[{site_name}] 鑾峰彇鍒楄〃椤靛け璐ワ紝璺宠繃銆?)
            continue

        # 鎻愬彇鏂伴椈閾炬帴
        raw_links = extract_elements(tree, config["xpaths"]["list_links"], is_list=True)
        print(f"[{site_name}] 鍒楄〃椤靛叡鍙戠幇 {len(raw_links)} 涓垵濮嬮摼鎺?)

        # 閾炬帴娓呮礂涓庢嫾鎺?
        processed_href = []
        for link in raw_links:
            if not link or "javascript" in link.lower():
                continue
            if link.startswith('http'):
                processed_href.append(link)
            else:
                link_without_dot = link.lstrip('.') if link.startswith('.') else link
                # 纭繚鎷兼帴鏃舵病鏈夊弻鏂滄潬闂
                if link_without_dot.startswith('/') and config["base_url"].endswith('/'):
                    full_link = config["base_url"] + link_without_dot[1:]
                elif not link_without_dot.startswith('/') and not config["base_url"].endswith('/'):
                    full_link = config["base_url"] + '/' + link_without_dot
                else:
                    full_link = config["base_url"] + link_without_dot
                processed_href.append(full_link)

        # 寮€濮嬮亶鍘嗘枃绔?
        new_records = []
        for article_url in processed_href:
            # 鍩虹棰戠巼鎺у埗锛岄槻姝㈣灏?
            time.sleep(random.uniform(1.0, 3.0))

            article_tree = get_html_tree(article_url, ua)
            if article_tree is None:
                continue

            try:
                # 浣跨敤澶氱骇澶囩敤 XPath 鎻愬彇鏁版嵁
                title = extract_elements(article_tree, config["xpaths"]["title"])
                pub_time = extract_elements(article_tree, config["xpaths"]["time"])
                content = extract_elements(article_tree, config["xpaths"]["content"])

                title = title if title else "鏃犳爣棰?
                pub_time = pub_time if pub_time else "鏃犳椂闂?

                # 鏁版嵁鍘婚噸鏍￠獙
                if title in existing_titles:
                    print(f"[-] 瑙﹀彂鍘婚噸璺宠繃: {title[:15]}...")
                    continue

                # 濡傛灉娌℃湁鎶撳彇鍒版鏂囷紝涔熻烦杩囷紙闃叉鎶撳彇鍒伴潪鏂伴椈椤甸潰锛?
                if not content:
                    print(f"[-] 鏃犳鏂囧唴瀹硅烦杩? {article_url}")
                    continue

                print(f"[+] 鎶撳彇鎴愬姛 ({pub_time}): {title[:15]}... | 鏂囨湰闀垮害: {len(content)}")

                new_records.append({
                    '鏃堕棿': pub_time,
                    '鏍囬': title,
                    '鍐呭': content,
                    '鏉ユ簮閾炬帴': article_url  # 琛ュ厖璁板綍閾炬帴锛屾柟渚垮悗缁函婧?
                })

                # 鍔犲叆闆嗗悎锛岄槻姝㈠悓涓€椤靛唴鏈夐噸澶嶉摼鎺ュ鑷撮噸澶嶆姄鍙?
                existing_titles.add(title)

            except Exception as e:
                print(f"瑙ｆ瀽 {article_url} 鏃跺嚭閿? {e}")

        # 鍚堝苟鏂版棫鏁版嵁锛屽苟鏇存柊瀛楀吀
        if new_records:
            new_df = pd.DataFrame(new_records)
            if not existing_df.empty:
                # 鏂版暟鎹斁鍦ㄦ渶涓婇潰
                updated_df = pd.concat([new_df, existing_df], ignore_index=True)
            else:
                updated_df = new_df

            all_sheets_data[site_name] = updated_df
            print(f"[{site_name}] 鏈鏂板 {len(new_records)} 鏉℃暟鎹€?)
        else:
            print(f"[{site_name}] 鏈娌℃湁鎶撳彇鍒版柊鐨勫閲忔暟鎹€?)

    # 3. 涓€娆℃€у皢鎵€鏈?sheet 鏁版嵁鍐欏叆 Excel
    if all_sheets_data:
        save_to_excel_multi_sheet(OUTPUT_PATH, all_sheets_data)

    elapsed_time = time.time() - start_time
    print(f"\n浠ｇ爜杩愯缁撴潫锛屾€昏€楁椂锛歿elapsed_time / 60:.2f} 鍒嗛挓")


if __name__ == '__main__':
    main()

