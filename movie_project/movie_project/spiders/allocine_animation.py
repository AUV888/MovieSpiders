import base64
import json
import re
from datetime import datetime
from urllib.parse import urljoin

import scrapy
from bs4 import BeautifulSoup

from movie_project.items import MovieItem


class AllocineAnimationSpider(scrapy.Spider):
    """抓取 AlloCiné 动画电影列表和详情页。"""

    name = "allocine_animation"
    allowed_domains = ["allocine.fr", "www.allocine.fr"]
    source_name = "AlloCiné"
    output_file_name = "allocine_animation_raw.json"
    page_count = 22

    async def start(self):
        """Scrapy 2.13 以后从这里开始发起请求。"""
        for i in range(0, self.page_count):
            page_no = i + 1
            url = (
                "https://www.allocine.fr/films/genre-13026/"
                + "?page="
                + str(page_no)
            )
            yield scrapy.Request(
                url=url,
                callback=self.parse_list,
                meta={"page_no": page_no},
            )

    def parse_list(self, response):
        """解析列表页，然后请求每一部电影的详情页。"""
        soup = BeautifulSoup(response.text, "lxml")
        cards = soup.select(".card.entity-card")
        page_no = response.meta["page_no"]
        rank_base = (page_no - 1) * 20
        card_index = 0

        for i in range(0, len(cards)):
            card = cards[i]
            title_link = card.select_one("a.meta-title-link")
            if title_link is None:
                continue

            href = title_link.get("href", "")
            if "fichefilm_gen_cfilm=" not in href:
                continue

            card_index = card_index + 1
            detail_url = urljoin(response.url, href)
            yield scrapy.Request(
                url=detail_url,
                callback=self.parse_detail,
                meta={"candidate_rank": rank_base + card_index},
            )

    def parse_detail(self, response):
        """解析 AlloCiné 详情页。"""
        soup = BeautifulSoup(response.text, "lxml")
        movie_data = self.read_jsonld_movie(soup)
        if movie_data is None:
            self.logger.warning("没有找到 JSON-LD：" + response.url)
            return

        graph = self.read_jsonld_graph(soup)
        people = {}
        for i in range(0, len(graph)):
            node = graph[i]
            if node.get("@type", "") == "Person":
                people[node.get("@id", "")] = node.get("name", "")

        genres = self.as_string_list(movie_data.get("genre", []))
        if self.has_animation(genres) is False:
            return

        score_data = movie_data.get("aggregateRating", {})
        if score_data == {}:
            return
        score_value = score_data.get("ratingValue")
        rating_count = score_data.get("ratingCount")
        if score_value is None:
            return
        if rating_count is None:
            return

        directors = []
        director_list = movie_data.get("director", [])
        for i in range(0, len(director_list)):
            person_id = director_list[i].get("@id", "")
            person_name = people.get(person_id, "")
            if person_name != "":
                directors.append(person_name)

        cast = []
        actor_list = movie_data.get("actor", [])
        for i in range(0, len(actor_list)):
            actor = actor_list[i].get("actor", {})
            person_id = actor.get("@id", "")
            person_name = people.get(person_id, "")
            if person_name != "":
                cast.append(person_name)
            if len(cast) >= 3:
                break

        if len(cast) == 0:
            actor_box = soup.select_one(
                ".meta-body-item.meta-body-actor"
            )
            if actor_box is not None:
                actor_links = actor_box.select(".dark-grey-link")
                for i in range(0, len(actor_links)):
                    name = actor_links[i].get_text(" ", strip=True)
                    if name != "" and name not in cast:
                        cast.append(name)
                    if len(cast) >= 3:
                        break

        film_id = self.read_film_id(response.url)
        entity_data = self.read_js_entities(soup, film_id)
        country_names = []
        nationality_list = entity_data.get("nationality", [])
        for i in range(0, len(nationality_list)):
            country = nationality_list[i]
            # 改了一下，要英文国名 e.g. Japan 而不是 Japon
            name = country.get("name", "")
            '''
            name = country.get("localizedName", "")
            if name == "":
                name = country.get("name", "")
            '''
            if name != "":
                country_names.append(name)

        release_date = entity_data.get("releaseDate", "")
        social = entity_data.get("social", {})
        want_count = social.get("user_note_i_want_to_see_count", "")

        '''
        title和original_title都保留，到时候清洗的时候再匹配？
        比如千与千寻：
        法语名字Le Voyage de Chihiro
        英文名字Spirited Away
        原始名字Sen to Chihiro no Kamikakushi
        '''
        title = movie_data.get("name", "")
        original_title = movie_data.get("alternateName", "")
        if original_title == title:
            original_title = ""

        item = MovieItem()
        item["source"] = self.source_name
        item["source_id"] = film_id
        item["source_url"] = response.url
        item["candidate_rank"] = response.meta.get("candidate_rank", 0)
        item["title"] = title
        item["original_title"] = original_title
        item["directors"] = directors
        item["cast"] = cast
        item["genres"] = genres
        item["country"] = "/".join(country_names)
        item["release_date_raw"] = release_date
        item["runtime_raw"] = movie_data.get("duration", "")
        item["score_raw"] = str(score_value)
        item["score_max"] = str(score_data.get("bestRating", "5"))
        item["rating_count_raw"] = str(rating_count)
        item["want_count_raw"] = str(want_count)
        item["critic_score_raw"] = ""
        item["audience_score_raw"] = str(score_value)
        item["original_language"] = ""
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

            graph = data.get("@graph", [])
            for j in range(0, len(graph)):
                if graph[j].get("@type") == "Movie":
                    return graph[j]
            if data.get("@type") == "Movie":
                return data
        return None

    def read_jsonld_graph(self, soup):
        """读取 JSON-LD 的 @graph 节点。"""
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
            graph = data.get("@graph", [])
            if len(graph) > 0:
                return graph
        return []

    def read_js_entities(self, soup, film_id):
        """读取详情页中的 jsEntities 数据。"""
        scripts = soup.find_all("script")
        for i in range(0, len(scripts)):
            text = scripts[i].string
            if text is None:
                text = scripts[i].get_text()
            if "var jsEntities =" not in text:
                continue

            match = re.search(
                r"var jsEntities = (\{.*?\});\s*",
                text,
                re.DOTALL,
            )
            if match is None:
                continue

            try:
                entities = json.loads(match.group(1))
            except json.JSONDecodeError:
                continue

            first_movie = {}
            for entity_id in entities:
                value = entities[entity_id]
                if not isinstance(value, dict):
                    continue
                if "nationality" in value and first_movie == {}:
                    first_movie = value

                current_id = value.get("id", "")
                if current_id == "" or film_id == "":
                    continue
                try:
                    decoded = base64.b64decode(current_id).decode("utf-8")
                except (ValueError, UnicodeDecodeError):
                    continue
                if decoded.endswith(":" + film_id):
                    return value

            if first_movie != {}:
                return first_movie
        return {}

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
            text = str(genres[i]).strip().lower()
            if text == "animation" or text == "动画":
                return True
        return False

    def read_film_id(self, url):
        """从 URL 中读取 AlloCiné 电影编号。"""
        match = re.search(r"cfilm=(\d+)", url)
        if match is None:
            return ""
        return match.group(1)
