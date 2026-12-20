import json
import os
from datetime import datetime


class RawJsonPipeline:
    """把每个 spider 抓到的数据保存成一个 JSON 文件。

    open_spider() 创建输出文件路径；
    process_item() 收集数据并按网址去重；
    close_spider() 把列表写入 JSON。
    """

    def __init__(self, raw_dir):
        self.raw_dir = raw_dir
        self.items = []
        self.seen_urls = []
        self.output_path = ""
        self.spider = None

    @classmethod
    def from_crawler(cls, crawler):
        """Scrapy 创建 pipeline 时会调用这个方法。"""
        raw_dir = crawler.settings.get("RAW_DATA_DIR")
        pipeline = cls(raw_dir)
        pipeline.spider = crawler.spider
        return pipeline

    def open_spider(self):
        """准备原始数据文件路径。"""
        if not os.path.exists(self.raw_dir):
            os.makedirs(self.raw_dir)

        file_name = self.spider.name + "_raw.json"
        if hasattr(self.spider, "output_file_name"):
            file_name = self.spider.output_file_name
        self.output_path = os.path.join(self.raw_dir, file_name)

    def process_item(self, item):
        """收集一条结果，同一个详情页只保存一次。"""
        url = item.get("source_url", "")
        if url in self.seen_urls:
            return item

        self.seen_urls.append(url)
        item_dict = {}
        for key in item.keys():
            item_dict[key] = item[key]
        self.items.append(item_dict)
        return item

    def close_spider(self):
        """爬虫结束时保存 JSON 文件。"""
        data = {}
        data["source"] = self.spider.source_name
        data["category"] = "动画"
        data["scraped_at"] = datetime.now().isoformat(timespec="seconds")
        data["count"] = len(self.items)
        data["items"] = self.items

        file_obj = open(self.output_path, "w", encoding="utf-8")
        try:
            json.dump(data, file_obj, ensure_ascii=False, indent=2)
        finally:
            file_obj.close()

        self.spider.logger.info(
            "原始数据已写入 %s，共 %d 条",
            self.output_path,
            len(self.items),
        )
