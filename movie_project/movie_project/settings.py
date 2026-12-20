import os


BASE_DIR = os.path.dirname(
    os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
)

BOT_NAME = "movie_project"
SPIDER_MODULES = ["movie_project.spiders"]
NEWSPIDER_MODULE = "movie_project.spiders"

USER_AGENT = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
    "AppleWebKit/537.36 (KHTML, like Gecko) "
    "Chrome/131.0 Safari/537.36"
)

# 遵守 robots.txt。课程要求每次请求至少间隔 3 秒。
ROBOTSTXT_OBEY = True
CONCURRENT_REQUESTS = 2
CONCURRENT_REQUESTS_PER_DOMAIN = 1
DOWNLOAD_DELAY = 3.0
DOWNLOAD_DELAY_JITTER = 0.5

AUTOTHROTTLE_ENABLED = True
AUTOTHROTTLE_START_DELAY = 3.0
AUTOTHROTTLE_MAX_DELAY = 12.0
AUTOTHROTTLE_TARGET_CONCURRENCY = 1.0
AUTOTHROTTLE_DEBUG = False

COOKIES_ENABLED = True
TELNETCONSOLE_ENABLED = False
DOWNLOAD_TIMEOUT = 45
RETRY_TIMES = 2
RETRY_HTTP_CODES = [429, 500, 502, 503, 504]

DEFAULT_REQUEST_HEADERS = {
    "Accept": (
        "text/html,application/xhtml+xml,application/json;q=0.9,"
        "*/*;q=0.8"
    ),
    "Accept-Language": "zh-CN,zh;q=0.9,en;q=0.8,fr;q=0.7",
}

ITEM_PIPELINES = {
    "movie_project.pipelines.RawJsonPipeline": 300,
}

RAW_DATA_DIR = os.path.join(BASE_DIR, "data", "raw")
DOWNLOADER_MIDDLEWARE_RESPONSE_EXCEPTIONS = True
FEED_EXPORT_ENCODING = "utf-8"
FEED_MODE = "create"
CLOSESPIDER_ITEMCOUNT = 300
LOG_LEVEL = "INFO"
