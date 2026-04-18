# crawler/code 使用说明

这个目录是一个“多站点新闻爬虫集合”，每个脚本可独立运行，输出为 Excel。

## 1. 环境要求

- Python 3.10+（建议 3.10/3.11）
- Windows / macOS / Linux

安装依赖：

```bash
pip install pandas requests lxml openpyxl beautifulsoup4 fake-useragent urllib3
```

## 2. 目录与脚本

- `中国证券.py`：中国证券报（多栏目，增量抓取）
- `21经济网/21jingji_spider.py`：21世纪经济报道（多频道，多线程详情抓取）
- `第一财经/第一财经.py`：第一财经（增量抓取）
- `经济观察网/eeo_spider.py`：经济观察网（全栏目，多线程）
- `财新网/caixin_spider.py`：财新网（多频道，多线程，按频道分别落盘）
- `证券时报/main.py` + `证券时报/config.py`：证券时报（模块化配置，多频道/关键词）

## 3. 如何运行

进入代码目录：

```bash
cd code
```

按需执行：

```bash
python 中国证券.py
python .\21经济网\21jingji_spider.py
python .\第一财经\第一财经.py
python .\经济观察网\eeo_spider.py
python .\财新网\caixin_spider.py
python .\证券时报\main.py
```

## 4. 输出路径（已改为相对路径）

所有脚本都会基于“项目根目录（`crawler/`）”输出到：

- `result/中国证券报/...`
- `result/21经济网/21世纪经济报道.xlsx`
- `result/第一财经/第一财经.xlsx`
- `result/经济观察网/经济观察网_全栏目爬取结果.xlsx`
- `result/财新网/*.xlsx`（每个频道一个文件）
- `result/证券时报/...`

说明：
- 不管你的项目放在什么路径，输出都会落到当前项目的 `result/` 目录下。
- 脚本会自动创建缺失目录。

## 5. 常用可调参数

- `中国证券.py`：`RUN_KEY`（`all` 或单栏目）
- `21jingji_spider.py`：`max_pages`、`max_workers`、`COOKIE`
- `第一财经.py`：`SITES_CONFIG`、`OUTPUT_PATH`
- `eeo_spider.py`：`main(max_pages, page_size, max_workers)`
- `caixin_spider.py`：`CHANNELS`、`MAX_WORKERS`
- `证券时报/main.py`：`TARGET_MODULE`（`ALL` / `新闻` / `快讯` / `关键词`）与 `max_pages`

## 6. 注意事项

- 目标网站改版后，XPath 可能需要调整。
- `21jingji_spider.py` 使用固定 Cookie，失效后需更新。
- 某些脚本默认抓取页数较大（例如 `max_pages=500`），耗时会长。
- 若 Excel 写入失败，请先关闭正在打开的目标文件。

## 7. 最简使用流程

1. 安装 Python 与依赖。
2. 进入 `code` 目录，运行一个脚本。
3. 到项目根目录下 `result/` 查看 Excel 结果。
4. 若报错，优先检查网络、Cookie、XPath、依赖版本。
