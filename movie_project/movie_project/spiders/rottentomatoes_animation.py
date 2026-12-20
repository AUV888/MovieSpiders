import json
import re
from datetime import datetime
from urllib.parse import quote
from urllib.parse import urljoin

import scrapy
from bs4 import BeautifulSoup

from movie_project.items import MovieItem


class RottenTomatoesAnimationSpider(scrapy.Spider):
    """抓取 Rotten Tomatoes 动画电影列表和详情页。"""

    name = "rottentomatoes_animation"
    allowed_domains = ["rottentomatoes.com", "www.rottentomatoes.com"]
    source_name = "Rotten Tomatoes"
    output_file_name = "rottentomatoes_animation_raw.json"
    first_api_url = (
        "https://www.rottentomatoes.com/cnapi/browse/"
        "movies_at_home/genres:animation~sort:critic_highest"
    )

    async def start(self):
        """Scrapy 2.13 以后从这里开始发起请求。"""
        self.list_page_count = 0
        self.seen_api_urls = []
        yield scrapy.Request(
            url=self.first_api_url,
            callback=self.parse_list,
            headers={"Accept": "application/json"},
            meta={"candidate_rank_base": 0},
        )

    def parse_list(self, response):
        """解析一页列表，再请求下一页和电影详情页。"""
        try:
            data = json.loads(response.text)
        except json.JSONDecodeError:
            self.logger.error("列表 JSON 解析失败：" + response.url)
            return

        self.seen_api_urls.append(response.url)
        self.list_page_count = self.list_page_count + 1

        grid = data.get("grid", {})
        items = grid.get("list", [])
        rank_base = response.meta.get("candidate_rank_base", 0)
        item_index = 0

        for i in range(0, len(items)):
            media_path = items[i].get("mediaUrl", "")
            if media_path == "":
                continue
            item_index = item_index + 1
            detail_url = urljoin(
                "https://www.rottentomatoes.com",
                media_path,
            )
            yield scrapy.Request(
                url=detail_url,
                callback=self.parse_detail,
                meta={
                    "candidate_rank": rank_base + item_index,
                    "release_date_hint": items[i].get(
                        "releaseDateText",
                        "",
                    ),
                },
            )

        page_info = data.get("pageInfo", {})
        end_cursor = page_info.get("endCursor", "")
        has_next = page_info.get("hasNextPage", False)
        if has_next and end_cursor != "" and self.list_page_count < 12:
            next_url = (
                self.first_api_url
                + "?after="
                + quote(end_cursor)
            )
            if next_url not in self.seen_api_urls:
                yield scrapy.Request(
                    url=next_url,
                    callback=self.parse_list,
                    headers={"Accept": "application/json"},
                    meta={
                        "candidate_rank_base": rank_base + len(items)
                    },
                )

    def parse_detail(self, response):
        """解析 Rotten Tomatoes 详情页。"""
        soup = BeautifulSoup(response.text, "lxml")
        movie_data = self.read_jsonld_movie(soup)
        score_data = self.read_scorecard(soup)
        if movie_data is None:
            self.logger.warning("详情字段不足：" + response.url)
            return
        if score_data is None:
            self.logger.warning("详情字段不足：" + response.url)
            return

        genres = self.as_string_list(movie_data.get("genre", []))
        if self.has_animation(genres) is False:
            return

        audience = score_data.get("audienceScore", {})
        audience_average = audience.get("averageRating", "")
        audience_percent = audience.get("scorePercent", "")
        if audience_average != "":
            score_raw = audience_average
            score_max = "5"
        elif audience_percent != "":
            score_raw = audience_percent.replace("%", "")
            score_max = "100"
        else:
            return

        rating_count_raw = audience.get("bandedRatingCount", "")
        if rating_count_raw == "":
            return

        directors = []
        director_list = movie_data.get("director", [])
        for i in range(0, len(director_list)):
            name = director_list[i].get("name", "")
            if name != "":
                directors.append(name)

        cast = []
        person_links = soup.select('a[data-qa="person-item"]')
        for i in range(0, len(person_links)):
            name_node = person_links[i].select_one(".name")
            role_node = person_links[i].select_one(".role")
            if name_node is None or role_node is None:
                continue
            role = role_node.get_text(" ", strip=True)
            if role.lower() == "director":
                continue
            name = name_node.get_text(" ", strip=True)
            if name != "" and name not in cast:
                cast.append(name)
            if len(cast) >= 3:
                break

        original_language = ""
        release_date = movie_data.get("dateCreated", "")
        release_date_hint = response.meta.get("release_date_hint", "")
        if release_date == "" and release_date_hint != "":
            release_date = release_date_hint

        runtime = ""
        info_items = soup.select('div[data-qa="item"]')
        for i in range(0, len(info_items)):
            label_node = info_items[i].select_one('[data-qa="item-label"]')
            value_node = info_items[i].select_one('[data-qa="item-value"]')
            if label_node is None or value_node is None:
                continue
            label = label_node.get_text(" ", strip=True)
            value = value_node.get_text(" ", strip=True)
            if label == "Original Language":
                original_language = value
            elif label.startswith("Release Date (Theaters)"):
                release_date = value
            elif label == "Runtime":
                runtime = value

        title = movie_data.get("name", "")
        title_clean = re.sub(r"\s*\(\d{4}\)\s*$", "", title)
        critics = score_data.get("criticsScore", {})

        item = MovieItem()
        item["source"] = self.source_name
        item["source_id"] = self.read_media_id(response.url)
        item["source_url"] = response.url
        item["candidate_rank"] = response.meta.get("candidate_rank", 0)
        item["title"] = title_clean
        item["original_title"] = title_clean
        item["directors"] = directors
        item["cast"] = cast
        item["genres"] = genres
        item["country"] = ""
        item["release_date_raw"] = release_date
        item["runtime_raw"] = runtime
        item["score_raw"] = str(score_raw)
        item["score_max"] = score_max
        item["rating_count_raw"] = rating_count_raw
        item["want_count_raw"] = ""
        item["critic_score_raw"] = critics.get("scorePercent", "")
        item["audience_score_raw"] = audience_percent
        item["original_language"] = original_language
        item["scraped_at"] = datetime.now().isoformat(timespec="seconds")
        yield item

    def read_jsonld_movie(self, soup):
        """从 JSON-LD 中读取 Movie 数据。"""
        scripts = soup.select('script[type="application/ld+json"]')
        for i in range(0, len(scripts)):
            text = scripts[i].string
            if text is None:
                text = scripts[i].get_text()
            if text.strip() == "":
                continue
            try:
                data = json.loads(text)
            except json.JSONDecodeError:
                continue
            if data.get("@type") == "Movie":
                return data
        return None

    def read_scorecard(self, soup):
        """读取评分 JSON。"""
        script = soup.select_one("script#media-scorecard-json")
        if script is None:
            return None
        text = script.string
        if text is None:
            text = script.get_text()
        try:
            return json.loads(text)
        except json.JSONDecodeError:
            return None

    def as_string_list(self, value):
        """把一个字段统一成列表。"""
        if isinstance(value, list):
            return value
        if value:
            return [str(value)]
        return []

    def has_animation(self, genres):
        """判断类型中是否包含 Animation。"""
        for i in range(0, len(genres)):
            if str(genres[i]).strip().lower() == "animation":
                return True
        return False

    def read_media_id(self, url):
        """从 /m/影片名 中读取影片编号。"""
        match = re.search(r"/m/([^/?#]+)", url)
        if match is None:
            return ""
        return match.group(1)
