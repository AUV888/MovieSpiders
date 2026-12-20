# Python 课程大作业：双网站动画电影口碑分析

本项目使用 Scrapy 抓取 AlloCiné 与 Rotten Tomatoes 公开的动画电影列表和详情数据，完成清洗、跨站匹配、Excel 汇总和统计分析。

## 数据源

- AlloCiné：`https://www.allocine.fr/films/genre-13026/`
- Rotten Tomatoes：
  `https://www.rottentomatoes.com/browse/movies_at_home/genres:animation~sort:critic_highest`

两个站点都设置了 `ROBOTSTXT_OBEY = True`、单域名并发 1 和`DOWNLOAD_DELAY = 3.0`。项目不抓取登录内容，不使用代理池。

跨站匹配会同时尝试主标题和 `alternateName`。片名无法对应时，只对剩余记录使用导演集合、上映年份和片长兜底；兜底候选必须在两个网站都唯一，存在歧义时保留为未匹配。

## 一键运行

```bash
python run_all.py
```

只根据已有原始文件重新生成结果：

```bash
python run_all.py --skip-crawl
```

也可以分步执行：

```bash
cd movie_project
scrapy crawl allocine_animation
scrapy crawl rottentomatoes_animation
cd ..
python process_movies.py
python make_charts.py
```

## 输出

- `data/raw/allocine_animation_raw.json`
- `data/raw/rottentomatoes_animation_raw.json`
- `data/processed/*.csv`
- `影视口碑信息汇总.xlsx`
- `outputs/analysis/*.json|*.csv|*.png`
- `real_report/real_report.md`
- `fake_report/lab_report.pdf`

## 主要模块

- `movie_project/movie_project/items.py`：原始字段定义。
- `movie_project/movie_project/spiders/allocine_animation.py`：
  AlloCiné 列表翻页与详情页解析。
- `movie_project/movie_project/spiders/rottentomatoes_animation.py`：
  Rotten Tomatoes 游标翻页与详情页解析。
- `movie_project/movie_project/pipelines.py`：保存两站原始 JSON。
- `process_movies.py`：清洗、匹配、Excel、统计分析和结果自检。
- `make_charts.py`：图表与执行日志截图。
- `run_all.py`：一键串联全部步骤。
