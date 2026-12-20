import scrapy


class MovieItem(scrapy.Item):
    """统一承接入库前的原始影片字段。

    该 Item 只负责字段定义，不做清洗。这样可以保留后续筛选、
    匹配和重新计算口碑分所需的全部信息。
    """

    source = scrapy.Field()
    source_id = scrapy.Field()
    source_url = scrapy.Field()
    candidate_rank = scrapy.Field()
    title = scrapy.Field()
    original_title = scrapy.Field()
    directors = scrapy.Field()
    cast = scrapy.Field()
    genres = scrapy.Field()
    country = scrapy.Field()
    release_date_raw = scrapy.Field()
    runtime_raw = scrapy.Field()
    score_raw = scrapy.Field()
    score_max = scrapy.Field()
    rating_count_raw = scrapy.Field()
    want_count_raw = scrapy.Field()
    critic_score_raw = scrapy.Field()
    audience_score_raw = scrapy.Field()
    original_language = scrapy.Field()
    scraped_at = scrapy.Field()
