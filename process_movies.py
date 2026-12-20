"""清洗两个网站的数据，生成 Excel 和统计分析结果。

这个脚本只读取已经抓好的 data/raw 目录，不会重新访问网站。
"""

import csv
import json
import math
import os
import re
from datetime import datetime

from openpyxl import Workbook
from openpyxl import load_workbook
from openpyxl.styles import Alignment
from openpyxl.styles import Font
from openpyxl.styles import PatternFill
from openpyxl.utils import get_column_letter

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
RAW_DIR = os.path.join(BASE_DIR, "data", "raw")
PROCESSED_DIR = os.path.join(BASE_DIR, "data", "processed")
ANALYSIS_DIR = os.path.join(BASE_DIR, "outputs", "analysis")
EXCEL_PATH = os.path.join(BASE_DIR, "影视口碑信息汇总.xlsx")

SOURCE_ONE = "AlloCiné"
SOURCE_TWO = "Rotten Tomatoes"
CATEGORY = "动画"

SHEET_ONE = "1-" + SOURCE_ONE + "-" + CATEGORY
SHEET_TWO = "2-" + SOURCE_TWO + "-" + CATEGORY
SHEET_THREE = "3-" + SOURCE_ONE + "-" + CATEGORY + "-TOP100"
SHEET_FOUR = "4-" + SOURCE_TWO + "-" + CATEGORY + "-TOP100"
SHEET_FIVE = "5-双网站-" + CATEGORY + "-共有影片"
SHEET_SIX = "6-双网站-" + CATEGORY + "-热度-TOP20"
SHEET_SEVEN = "7-双网站-" + CATEGORY + "-综合口碑-TOP20"

STANDARD_COLUMNS = [
    "片名",
    "导演",
    "主演",
    "影片类型",
    "制片国家/地区",
    "上映日期",
    "片长",
    "评分",
    "评价人数",
    "想看人数",
]


def ensure_folder(folder_path):
    """如果目录不存在就创建目录。"""
    if os.path.exists(folder_path):
        return
    os.makedirs(folder_path)


def clean_text(value):
    """清理一个字段的空格和换行。"""
    if value is None:
        return ""

    if isinstance(value, list):
        result = ""
        for i in range(0, len(value)):
            item = clean_text(value[i])
            if item == "":
                continue
            if result != "":
                result = result + " / "
            result = result + item
        return result

    text = str(value)
    text = text.replace("\u3000", " ")
    text = re.sub(r"\s+", " ", text)
    return text.strip()


def parse_number(value):
    """把“1.2 万”和“25,000+ Ratings”转成整数。"""
    text = clean_text(value)
    if text == "":
        return 0

    match = re.search(r"(\d+(?:,\d{3})*(?:\.\d+)?)", text)
    if match is None:
        return 0

    number_text = match.group(1).replace(",", "")
    try:
        number = float(number_text)
    except ValueError:
        return 0

    if "亿" in text:
        number = number * 100000000
    elif "万" in text:
        number = number * 10000
    elif re.search(r"\d\s*[wW]\b", text) is not None:
        number = number * 10000
    return int(round(number))


def make_date(year, month, day):
    """把年月日拼成 YYYY-MM-DD。"""
    try:
        date_value = datetime(year, month, day)
    except ValueError:
        return ""

    year_text = str(date_value.year)
    month_text = str(date_value.month)
    day_text = str(date_value.day)
    if len(month_text) == 1:
        month_text = "0" + month_text
    if len(day_text) == 1:
        day_text = "0" + day_text
    return year_text + "-" + month_text + "-" + day_text


def normalize_date(value):
    """把常见日期写法统一成 YYYY-MM-DD。"""
    text = clean_text(value)
    if text == "":
        return ""

    match = re.search(
        r"((?:19|20)\d{2})-(\d{1,2})-(\d{1,2})",
        text,
    )
    if match is not None:
        return make_date(
            int(match.group(1)),
            int(match.group(2)),
            int(match.group(3)),
        )

    match = re.search(
        r"((?:19|20)\d{2})[/.](\d{1,2})[/.](\d{1,2})",
        text,
    )
    if match is not None:
        return make_date(
            int(match.group(1)),
            int(match.group(2)),
            int(match.group(3)),
        )

    date_formats = [
        "%b %d, %Y",
        "%B %d, %Y",
        "%d %b %Y",
        "%d %B %Y",
    ]
    date_text_match = re.search(
        r"([A-Za-z]{3,9}\s+\d{1,2},\s+(?:19|20)\d{2})",
        text,
    )
    if date_text_match is not None:
        for i in range(0, len(date_formats)):
            try:
                parsed = datetime.strptime(
                    date_text_match.group(1),
                    date_formats[i],
                )
                return make_date(
                    parsed.year,
                    parsed.month,
                    parsed.day,
                )
            except ValueError:
                pass

    match = re.search(
        r"((?:19|20)\d{2})\s*[年/-]\s*(\d{1,2})",
        text,
    )
    if match is not None:
        return make_date(int(match.group(1)), int(match.group(2)), 1)

    match = re.search(r"(?:19|20)\d{2}", text)
    if match is not None:
        return match.group(0) + "-01-01"
    return ""


def parse_runtime(value):
    """把片长文本转换成整数分钟。"""
    text = clean_text(value)
    if text == "":
        return 0

    match = re.search(
        r"PT(?:(\d+)H)?(?:(\d+)M)?",
        text,
        re.IGNORECASE,
    )
    if match is not None:
        hours = 0
        minutes = 0
        if match.group(1) is not None:
            hours = int(match.group(1))
        if match.group(2) is not None:
            minutes = int(match.group(2))
        return hours * 60 + minutes

    hour_match = re.search(
        r"(\d+)\s*(?:h|小时|hour|hours)",
        text,
        re.IGNORECASE,
    )
    minute_match = re.search(
        r"(\d+)\s*(?:m|min|分钟|minute|minutes)",
        text,
        re.IGNORECASE,
    )
    hours = 0
    minutes = 0
    if hour_match is not None:
        hours = int(hour_match.group(1))
    if minute_match is not None:
        minutes = int(minute_match.group(1))
    if hours > 0 or minutes > 0:
        return hours * 60 + minutes

    number_match = re.search(r"\d+", text)
    if number_match is not None:
        return int(number_match.group(0))
    return 0


def normalize_score(raw_score, score_max):
    """把网站评分换算成十分制。"""
    try:
        score_value = float(clean_text(raw_score).replace("%", ""))
        maximum = float(clean_text(score_max))
    except ValueError:
        return 0.0

    if maximum <= 0:
        return 0.0
    score = score_value * 10.0 / maximum
    if score < 0:
        score = 0.0
    if score > 10:
        score = 10.0
    return round(score, 2)


def normalize_title(value):
    """生成用于比对的标题键。

    输入：原始标题字符串。
    输出：去重音、统一大小写和标点后的字符串；保留非拉丁文字。
    """
    import unicodedata

    text = clean_text(value)
    text = unicodedata.normalize("NFKD", text)
    result = ""
    for i in range(0, len(text)):
        if unicodedata.combining(text[i]) == 0:
            result = result + text[i]
    text = result
    text = text.lower()
    text = text.replace("œ", "oe")
    text = text.replace("æ", "ae")
    text = text.replace("&", " and ")
    text = re.sub(r"[^\w]+", " ", text)
    text = text.replace("_", " ")
    return " ".join(text.split())


def make_title_keys(title, original_title):
    """整理一条影片记录的全部候选片名。

    输入：网站主标题和 alternateName 字段。
    输出：两个字符串列表，分别是清理后的候选片名和标准化后的匹配键。
    空标题以及重复标题只保留一次。
    """
    candidates = [title, original_title]
    titles = []
    keys = []
    for i in range(0, len(candidates)):
        candidate = clean_text(candidates[i])
        if candidate == "":
            continue
        key = normalize_title(candidate)
        if key == "" or key in keys:
            continue
        titles.append(candidate)
        keys.append(key)
    return titles, keys


def make_person_keys(value):
    """把导演字段转换成用于比对的姓名列表。

    输入：爬虫保存的导演列表，或已经用“ / ”连接的字符串。
    输出：标准化、去重后的姓名列表。
    """
    names = []
    if isinstance(value, list):
        names = value
    else:
        text = clean_text(value)
        if text != "":
            names = text.split(" / ")

    keys = []
    for i in range(0, len(names)):
        key = normalize_title(names[i])
        if key != "" and key not in keys:
            keys.append(key)
    return keys


def read_raw_items(file_path):
    """读取一个原始 JSON 文件并返回 items 列表。"""
    if not os.path.exists(file_path):
        raise ValueError("找不到文件：" + file_path)

    file_obj = open(file_path, "r", encoding="utf-8")
    try:
        data = json.load(file_obj)
    finally:
        file_obj.close()
    return data["items"]


def clean_one_item(item):
    """清洗一条爬虫原始记录。"""
    title = clean_text(item.get("title", ""))
    original_title = clean_text(item.get("original_title", ""))
    release_date = normalize_date(item.get("release_date_raw", ""))
    if release_date == "":
        release_date = normalize_date(title)

    country = clean_text(item.get("country", ""))
    if country == "":
        country = "未提供"

    match_titles, match_keys = make_title_keys(title, original_title)

    row = {}
    row["片名"] = title
    row["导演"] = clean_text(item.get("directors", ""))
    row["主演"] = clean_text(item.get("cast", ""))
    row["影片类型"] = clean_text(item.get("genres", ""))
    row["制片国家/地区"] = country
    row["上映日期"] = release_date
    row["片长"] = parse_runtime(item.get("runtime_raw", ""))
    row["评分"] = normalize_score(
        item.get("score_raw", ""),
        item.get("score_max", ""),
    )
    row["评价人数"] = parse_number(item.get("rating_count_raw", ""))
    row["想看人数"] = parse_number(item.get("want_count_raw", ""))
    row["source"] = clean_text(item.get("source", ""))
    row["source_id"] = clean_text(item.get("source_id", ""))
    row["source_url"] = clean_text(item.get("source_url", ""))
    row["candidate_rank"] = int(item.get("candidate_rank", 0))
    row["original_title"] = original_title
    row["match_titles"] = match_titles
    row["match_keys"] = match_keys
    row["director_keys"] = make_person_keys(item.get("directors", ""))
    row["critic_score_raw"] = clean_text(item.get("critic_score_raw", ""))
    row["audience_score_raw"] = clean_text(item.get("audience_score_raw", ""))
    row["original_language"] = clean_text(item.get("original_language", ""))
    return row


def sort_records_by_rating(records):
    """按评分和评价人数从高到低排序。"""
    records.sort(
        key=lambda record: (record["评分"], record["评价人数"]),
        reverse=True,
    )


def clean_source_data(raw_items, source_name):
    """清洗一个网站的数据，并去掉不完整记录。"""
    records = []
    used_ids = []

    for i in range(0, len(raw_items)):
        item = raw_items[i]
        if clean_text(item.get("source", "")) != source_name:
            continue

        record = clean_one_item(item)
        source_id = record["source_id"]
        if source_id != "":
            if source_id in used_ids:
                continue
            used_ids.append(source_id)

        if record["片名"] == "":
            continue
        if record["上映日期"] == "":
            continue
        if record["片长"] <= 0:
            continue
        if record["导演"] == "":
            continue
        if record["主演"] == "":
            continue
        if len(record["主演"].split(" / ")) < 3:
            continue
        if record["评分"] <= 0:
            continue
        if record["评价人数"] <= 0:
            continue
        records.append(record)

    sort_records_by_rating(records)
    return records


def make_standard_rows(records):
    """只保留 Excel 需要的十个标准字段。"""
    rows = []
    for i in range(0, len(records)):
        record = records[i]
        row = {}
        for j in range(0, len(STANDARD_COLUMNS)):
            column = STANDARD_COLUMNS[j]
            row[column] = record[column]
        rows.append(row)
    return rows


def make_title_lookup(records):
    """用全部候选标题和年份建立索引。

    输入：已经清洗的影片记录列表。
    输出：以“标题键|年份”为键、记录下标列表为值的字典。
    """
    lookup = {}
    for i in range(0, len(records)):
        record = records[i]
        year = record["上映日期"][0:4]
        for j in range(0, len(record["match_keys"])):
            key = record["match_keys"][j] + "|" + year
            if key not in lookup:
                lookup[key] = []
            lookup[key].append(i)
    return lookup


def sort_title_candidates(candidates):
    """把标题候选按匹配质量从高到低排列。

    输入：候选配对字典列表。
    输出：无；直接修改原列表。年份差优先，其次比较片长差。
    """
    candidates.sort(
        key=lambda candidate: (
            candidate["year_difference"],
            candidate["runtime_difference"],
        )
    )


def match_by_titles(records_one, records_two):
    """用全部候选片名、年份和片长进行一对一匹配。

    输入：两个网站已清洗的记录列表。
    输出：matched、used_one、used_two 三个列表。
    同一条记录最多出现在一对匹配中；年份允许相差一年，片长允许相差八分钟。
    """
    lookup_two = make_title_lookup(records_two)
    candidates = []

    for i in range(0, len(records_one)):
        record_one = records_one[i]
        year_one = int(record_one["上映日期"][0:4])
        for year_delta in range(-1, 2):
            year_key = str(year_one + year_delta)
            for j in range(0, len(record_one["match_keys"])):
                key = record_one["match_keys"][j] + "|" + year_key
                if key not in lookup_two:
                    continue
                indexes = lookup_two[key]
                for k in range(0, len(indexes)):
                    index_two = indexes[k]
                    record_two = records_two[index_two]
                    runtime_difference = abs(record_one["片长"] - record_two["片长"])
                    if runtime_difference > 8:
                        continue
                    year_two = int(record_two["上映日期"][0:4])
                    candidate = {}
                    candidate["index_one"] = i
                    candidate["index_two"] = index_two
                    candidate["year_difference"] = abs(year_one - year_two)
                    candidate["runtime_difference"] = runtime_difference
                    candidates.append(candidate)

    sort_title_candidates(candidates)
    used_one = []
    used_two = []
    for i in range(0, len(records_one)):
        used_one.append(False)
    for i in range(0, len(records_two)):
        used_two.append(False)

    matched = []
    for i in range(0, len(candidates)):
        candidate = candidates[i]
        index_one = candidate["index_one"]
        index_two = candidate["index_two"]
        if used_one[index_one] or used_two[index_two]:
            continue
        used_one[index_one] = True
        used_two[index_two] = True
        record_one = records_one[index_one]
        record_two = records_two[index_two]
        record_one["match_method"] = "片名"
        record_two["match_method"] = "片名"
        matched.append((record_one, record_two))
    return matched, used_one, used_two


def have_same_directors(record_one, record_two):
    """判断两个网站记录的导演集合是否完全相同。

    输入：两条已清洗的影片记录。
    输出：导演姓名不重复且集合相同返回 True，否则返回 False。
    顺序不同不影响结果；一方缺少导演或多出一位导演都视为不同。
    """
    keys_one = record_one["director_keys"]
    keys_two = record_two["director_keys"]
    if len(keys_one) == 0 or len(keys_two) == 0:
        return False
    if len(keys_one) != len(keys_two):
        return False
    for i in range(0, len(keys_one)):
        if keys_one[i] not in keys_two:
            return False
    for i in range(0, len(keys_two)):
        if keys_two[i] not in keys_one:
            return False
    return True


def metadata_can_match(record_one, record_two):
    """判断两条记录的导演、年份和片长是否足以作为兜底依据。

    输入：两条已清洗的影片记录。
    输出：三个条件都满足返回 True。该函数只判断条件，不判断候选是否唯一。
    无片名证据时条件更严格：导演集合完全相同、年份相同、片长差不超过两分钟。
    """
    if have_same_directors(record_one, record_two) is False:
        return False
    year_one = int(record_one["上映日期"][0:4])
    year_two = int(record_two["上映日期"][0:4])
    if year_one != year_two:
        return False
    if abs(record_one["片长"] - record_two["片长"]) > 2:
        return False
    return True


def match_by_metadata(records_one, records_two, used_one, used_two):
    """在标题未匹配的记录中，用导演、年份和片长补充匹配。

    输入：两个网站记录列表，以及标题阶段标记已使用记录的列表。
    输出：新增的匹配对列表。只接受双方都唯一的候选，存在歧义时放弃匹配。
    """
    pairs = []
    count_one = []
    count_two = []
    for i in range(0, len(records_one)):
        count_one.append(0)
    for i in range(0, len(records_two)):
        count_two.append(0)

    for i in range(0, len(records_one)):
        if used_one[i]:
            continue
        for j in range(0, len(records_two)):
            if used_two[j]:
                continue
            if metadata_can_match(records_one[i], records_two[j]) is False:
                continue
            pair = [i, j]
            pairs.append(pair)
            count_one[i] = count_one[i] + 1
            count_two[j] = count_two[j] + 1

    matched = []
    for i in range(0, len(pairs)):
        index_one = pairs[i][0]
        index_two = pairs[i][1]
        if count_one[index_one] != 1 or count_two[index_two] != 1:
            continue
        used_one[index_one] = True
        used_two[index_two] = True
        record_one = records_one[index_one]
        record_two = records_two[index_two]
        record_one["match_method"] = "导演、年份和片长"
        record_two["match_method"] = "导演、年份和片长"
        matched.append((record_one, record_two))
    return matched


def match_common_movies(records_one, records_two):
    """匹配两个网站中的同一部影片。

    输入：两个网站已清洗的记录列表。
    输出：匹配对列表，每一项为 (网站一记录, 网站二记录)。
    先尝试所有候选片名，再对剩余记录使用导演、年份和片长兜底。
    """
    matched, used_one, used_two = match_by_titles(
        records_one,
        records_two,
    )
    extra_matched = match_by_metadata(
        records_one,
        records_two,
        used_one,
        used_two,
    )
    for i in range(0, len(extra_matched)):
        matched.append(extra_matched[i])
    return matched


def sort_common_pairs(matched):
    """按两站评分之和从高到低排列共有影片。"""
    matched.sort(
        key=lambda pair: (
            pair[0]["评分"] + pair[1]["评分"],
            pair[0]["评价人数"] + pair[1]["评价人数"],
        ),
        reverse=True,
    )


def build_common_rows(matched):
    """生成共有影片工作表的逐站记录。"""
    sort_common_pairs(matched)
    rows = []
    for i in range(0, len(matched)):
        record_one = matched[i][0]
        record_two = matched[i][1]

        row_one = {}
        for j in range(0, len(STANDARD_COLUMNS)):
            column = STANDARD_COLUMNS[j]
            row_one[column] = record_one[column]
        row_one["数据来源"] = SOURCE_ONE
        rows.append(row_one)

        row_two = {}
        for j in range(0, len(STANDARD_COLUMNS)):
            column = STANDARD_COLUMNS[j]
            row_two[column] = record_two[column]
        row_two["数据来源"] = SOURCE_TWO
        rows.append(row_two)
    return rows


def calculate_composite(record_one, record_two):
    """计算一部影片的综合口碑分。"""
    heat_one = max(record_one["评价人数"], record_one["想看人数"])
    heat_two = max(record_two["评价人数"], record_two["想看人数"])
    weight_one = math.log1p(heat_one)
    weight_two = math.log1p(heat_two)
    weight_total = weight_one + weight_two

    weighted_score = (
        record_one["评分"] * weight_one + record_two["评分"] * weight_two
    ) / weight_total
    difference = abs(record_one["评分"] - record_two["评分"])
    consistency = 10.0 - difference

    score = 0.90 * weighted_score + 0.10 * consistency
    return round(score, 2)


def sort_hot_rows(rows):
    """按热度从高到低排序。"""
    rows.sort(key=lambda row: row["热度合计"], reverse=True)


def build_heat_rows(matched):
    """生成共有影片热度 TOP20。"""
    all_rows = []
    for i in range(0, len(matched)):
        record_one = matched[i][0]
        record_two = matched[i][1]
        row = {}
        row["片名"] = record_two["片名"]
        row["导演"] = record_two["导演"]
        if row["导演"] == "":
            row["导演"] = record_one["导演"]
        row["主演"] = record_two["主演"]
        if row["主演"] == "":
            row["主演"] = record_one["主演"]
        row["上映日期"] = record_two["上映日期"]
        if row["上映日期"] == "":
            row["上映日期"] = record_one["上映日期"]
        row["片长"] = record_two["片长"]
        if row["片长"] == 0:
            row["片长"] = record_one["片长"]
        row["评价总人数"] = record_one["评价人数"] + record_two["评价人数"]
        row["想看总人数"] = record_one["想看人数"] + record_two["想看人数"]
        row[SOURCE_ONE + "评分"] = record_one["评分"]
        row[SOURCE_TWO + "评分"] = record_two["评分"]
        row["热度合计"] = row["评价总人数"] + row["想看总人数"]
        all_rows.append(row)

    sort_hot_rows(all_rows)
    result = []
    count = 20
    if len(all_rows) < count:
        count = len(all_rows)
    for i in range(0, count):
        row = all_rows[i]
        output = {}
        output["序号"] = i + 1
        output["片名"] = row["片名"]
        output["导演"] = row["导演"]
        output["主演"] = row["主演"]
        output["上映日期"] = row["上映日期"]
        output["片长"] = row["片长"]
        output["评价总人数"] = row["评价总人数"]
        output["想看总人数"] = row["想看总人数"]
        output[SOURCE_ONE + "评分"] = row[SOURCE_ONE + "评分"]
        output[SOURCE_TWO + "评分"] = row[SOURCE_TWO + "评分"]
        result.append(output)
    return result


def build_reputation_rows(matched):
    """生成共有影片综合口碑 TOP20。"""
    all_rows = []
    for i in range(0, len(matched)):
        record_one = matched[i][0]
        record_two = matched[i][1]
        row = {}
        row["片名"] = record_two["片名"]
        row["导演"] = record_two["导演"]
        if row["导演"] == "":
            row["导演"] = record_one["导演"]
        row["主演"] = record_two["主演"]
        if row["主演"] == "":
            row["主演"] = record_one["主演"]
        row["上映日期"] = record_two["上映日期"]
        if row["上映日期"] == "":
            row["上映日期"] = record_one["上映日期"]
        row["片长"] = record_two["片长"]
        if row["片长"] == 0:
            row["片长"] = record_one["片长"]
        row["综合口碑分"] = calculate_composite(record_one, record_two)
        row["评价人数"] = record_one["评价人数"] + record_two["评价人数"]
        all_rows.append(row)

    all_rows.sort(
        key=lambda row: (row["综合口碑分"], row["评价人数"]),
        reverse=True,
    )

    result = []
    count = 20
    if len(all_rows) < count:
        count = len(all_rows)
    for i in range(0, count):
        row = all_rows[i]
        output = {}
        output["序号"] = i + 1
        output["片名"] = row["片名"]
        output["导演"] = row["导演"]
        output["主演"] = row["主演"]
        output["上映日期"] = row["上映日期"]
        output["片长"] = row["片长"]
        output["综合口碑分"] = row["综合口碑分"]
        result.append(output)
    return result


def write_one_sheet(workbook, sheet_name, columns, rows):
    """写一个工作表并设置简单格式。"""
    sheet = workbook.create_sheet(sheet_name)
    sheet.append(columns)
    for i in range(0, len(rows)):
        values = []
        for j in range(0, len(columns)):
            column = columns[j]
            values.append(rows[i].get(column, ""))
        sheet.append(values)

    header_fill = PatternFill("solid", fgColor="1F4E78")
    for cell in sheet[1]:
        cell.font = Font(color="FFFFFF", bold=True)
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center")

    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions
    for i in range(2, sheet.max_row + 1):
        for j in range(1, sheet.max_column + 1):
            cell = sheet.cell(row=i, column=j)
            cell.alignment = Alignment(vertical="top", wrap_text=True)

    for j in range(0, len(columns)):
        column_name = columns[j]
        width = 14
        if column_name == "片名":
            width = 32
        elif column_name == "导演":
            width = 28
        elif column_name == "主演":
            width = 36
        elif column_name == "影片类型":
            width = 24
        elif column_name == "上映日期":
            width = 14
        elif column_name == "数据来源":
            width = 18
        sheet.column_dimensions[get_column_letter(j + 1)].width = width

        if column_name == "评分":
            for i in range(2, sheet.max_row + 1):
                sheet.cell(row=i, column=j + 1).number_format = "0.00"
        if column_name == SOURCE_ONE + "评分":
            for i in range(2, sheet.max_row + 1):
                sheet.cell(row=i, column=j + 1).number_format = "0.00"
        if column_name == SOURCE_TWO + "评分":
            for i in range(2, sheet.max_row + 1):
                sheet.cell(row=i, column=j + 1).number_format = "0.00"
        if column_name == "综合口碑分":
            for i in range(2, sheet.max_row + 1):
                sheet.cell(row=i, column=j + 1).number_format = "0.00"


def write_excel(
    records_one,
    records_two,
    common_rows,
    heat_rows,
    reputation_rows,
):
    """生成课程要求的七个 Excel 工作表。"""
    workbook = Workbook()
    workbook.remove(workbook.active)

    one_rows = make_standard_rows(records_one)
    two_rows = make_standard_rows(records_two)
    top_one_rows = []
    top_two_rows = []
    count_one = 100
    if len(one_rows) < count_one:
        count_one = len(one_rows)
    count_two = 100
    if len(two_rows) < count_two:
        count_two = len(two_rows)
    for i in range(0, count_one):
        top_one_rows.append(one_rows[i])
    for i in range(0, count_two):
        top_two_rows.append(two_rows[i])

    write_one_sheet(workbook, SHEET_ONE, STANDARD_COLUMNS, one_rows)
    write_one_sheet(workbook, SHEET_TWO, STANDARD_COLUMNS, two_rows)
    write_one_sheet(
        workbook,
        SHEET_THREE,
        STANDARD_COLUMNS,
        top_one_rows,
    )
    write_one_sheet(
        workbook,
        SHEET_FOUR,
        STANDARD_COLUMNS,
        top_two_rows,
    )
    write_one_sheet(
        workbook,
        SHEET_FIVE,
        STANDARD_COLUMNS + ["数据来源"],
        common_rows,
    )
    write_one_sheet(
        workbook,
        SHEET_SIX,
        [
            "序号",
            "片名",
            "导演",
            "主演",
            "上映日期",
            "片长",
            "评价总人数",
            "想看总人数",
            SOURCE_ONE + "评分",
            SOURCE_TWO + "评分",
        ],
        heat_rows,
    )
    write_one_sheet(
        workbook,
        SHEET_SEVEN,
        [
            "序号",
            "片名",
            "导演",
            "主演",
            "上映日期",
            "片长",
            "综合口碑分",
        ],
        reputation_rows,
    )
    workbook.save(EXCEL_PATH)


def write_csv(file_path, columns, rows):
    """写普通 CSV 文件。"""
    file_obj = open(
        file_path,
        "w",
        encoding="utf-8-sig",
        newline="",
    )
    try:
        writer = csv.DictWriter(file_obj, fieldnames=columns)
        writer.writeheader()
        for i in range(0, len(rows)):
            output = {}
            for j in range(0, len(columns)):
                column = columns[j]
                output[column] = rows[i].get(column, "")
            writer.writerow(output)
    finally:
        file_obj.close()


def average(values):
    """手写平均值。"""
    total = 0.0
    for i in range(0, len(values)):
        total = total + values[i]
    return total / len(values)


def analyze(records_one, records_two, matched):
    """计算评分偏差和综合排名变化分析。"""
    differences = []
    comparison_rows = []
    site_one_scores = []
    site_two_scores = []
    composite_scores = []

    for i in range(0, len(matched)):
        record_one = matched[i][0]
        record_two = matched[i][1]
        score_one = record_one["评分"]
        score_two = record_two["评分"]
        difference = score_two - score_one
        site_one_scores.append(score_one)
        site_two_scores.append(score_two)
        differences.append(difference)
        composite_scores.append(calculate_composite(record_one, record_two))

        row = {}
        row["片名"] = record_two["片名"]
        row[SOURCE_ONE + "评分"] = score_one
        row[SOURCE_TWO + "评分"] = score_two
        row["差值"] = round(difference, 2)
        row["评分绝对差"] = round(abs(difference), 2)
        comparison_rows.append(row)

    comparison_rows.sort(
        key=lambda row: row["评分绝对差"],
        reverse=True,
    )
    composite_order = list(range(0, len(matched)))
    single_order = list(range(0, len(matched)))
    composite_order.sort(
        key=lambda index: composite_scores[index],
        reverse=True,
    )
    single_order.sort(
        key=lambda index: site_two_scores[index],
        reverse=True,
    )

    composite_rank = []
    single_rank = []
    for i in range(0, len(matched)):
        composite_rank.append(0)
        single_rank.append(0)
    for i in range(0, len(composite_order)):
        composite_rank[composite_order[i]] = i + 1
    for i in range(0, len(single_order)):
        single_rank[single_order[i]] = i + 1

    rank_rows = []
    for i in range(0, len(matched)):
        record_two = matched[i][1]
        change = single_rank[i] - composite_rank[i]
        row = {}
        row["片名"] = record_two["片名"]
        row["综合口碑分"] = composite_scores[i]
        row["综合排名"] = composite_rank[i]
        row[SOURCE_TWO + "评分"] = record_two["评分"]
        row["单站排名"] = single_rank[i]
        row["名次变化"] = change
        row["绝对名次变化"] = abs(change)
        rank_rows.append(row)
    rank_rows.sort(
        key=lambda row: row["绝对名次变化"],
        reverse=True,
    )

    higher_count = 0
    for i in range(0, len(differences)):
        if differences[i] > 0:
            higher_count = higher_count + 1

    mean_rank_change = 0.0
    for i in range(0, len(rank_rows)):
        mean_rank_change = mean_rank_change + rank_rows[i]["绝对名次变化"]
    mean_rank_change = mean_rank_change / len(rank_rows)

    largest_gaps = []
    for i in range(0, 5):
        if i < len(comparison_rows):
            largest_gaps.append(comparison_rows[i])

    largest_rank_changes = []
    for i in range(0, 5):
        if i < len(rank_rows):
            largest_rank_changes.append(rank_rows[i])

    result = {}
    result["site_one_count"] = len(records_one)
    result["site_two_count"] = len(records_two)
    result["common_count"] = len(matched)
    result["site_one_average"] = round(average(site_one_scores), 3)
    result["site_two_average"] = round(average(site_two_scores), 3)
    result["average_difference_rt_minus_allocine"] = round(
        average(differences),
        3,
    )
    result["rt_higher_count"] = higher_count
    result["largest_rating_gaps"] = largest_gaps
    result["ranking_difference_average"] = round(mean_rank_change, 2)
    result["largest_rank_changes"] = largest_rank_changes
    return result, comparison_rows, rank_rows


def check_result_file():
    """重新打开 Excel，只检查几张表的基本数量。"""
    checks = []
    workbook = load_workbook(EXCEL_PATH, read_only=True, data_only=True)
    names = workbook.sheetnames
    expected_names = [
        SHEET_ONE,
        SHEET_TWO,
        SHEET_THREE,
        SHEET_FOUR,
        SHEET_FIVE,
        SHEET_SIX,
        SHEET_SEVEN,
    ]
    check = {}
    check["检查项"] = "工作表数量和顺序"
    check["结果"] = names == expected_names
    check["说明"] = " / ".join(names)
    checks.append(check)

    sheet_one = workbook[SHEET_ONE]
    sheet_two = workbook[SHEET_TWO]
    count_one = sheet_one.max_row - 1
    count_two = sheet_two.max_row - 1
    check = {}
    check["检查项"] = "每站不少于 200 部"
    check["结果"] = count_one >= 200 and count_two >= 200
    check["说明"] = (
        SOURCE_ONE + "=" + str(count_one) + "，" + SOURCE_TWO + "=" + str(count_two)
    )
    checks.append(check)

    sheet_five = workbook[SHEET_FIVE]
    common_count = (sheet_five.max_row - 1) // 2
    check = {}
    check["检查项"] = "共有影片不少于 20 部"
    check["结果"] = common_count >= 20
    check["说明"] = "共有影片=" + str(common_count)
    checks.append(check)

    workbook.close()
    return checks


def write_analysis_files(analysis, comparison_rows, rank_rows):
    """把统计结果写成 JSON 和 CSV。"""
    json_path = os.path.join(ANALYSIS_DIR, "analysis_results.json")
    file_obj = open(json_path, "w", encoding="utf-8")
    try:
        json.dump(analysis, file_obj, ensure_ascii=False, indent=2)
    finally:
        file_obj.close()

    write_csv(
        os.path.join(ANALYSIS_DIR, "rating_comparison.csv"),
        [
            "片名",
            SOURCE_ONE + "评分",
            SOURCE_TWO + "评分",
            "差值",
            "评分绝对差",
        ],
        comparison_rows,
    )
    write_csv(
        os.path.join(ANALYSIS_DIR, "rank_changes.csv"),
        [
            "片名",
            "综合口碑分",
            "综合排名",
            SOURCE_TWO + "评分",
            "单站排名",
            "名次变化",
            "绝对名次变化",
        ],
        rank_rows,
    )


def main():
    """执行完整的离线数据处理流程。"""
    ensure_folder(PROCESSED_DIR)
    ensure_folder(ANALYSIS_DIR)

    raw_one = read_raw_items(os.path.join(RAW_DIR, "allocine_animation_raw.json"))
    raw_two = read_raw_items(os.path.join(RAW_DIR, "rottentomatoes_animation_raw.json"))
    records_one = clean_source_data(raw_one, SOURCE_ONE)
    records_two = clean_source_data(raw_two, SOURCE_TWO)

    matched = match_common_movies(records_one, records_two)
    if len(records_one) < 200 or len(records_two) < 200:
        raise ValueError("有效影片数量不足 200 部")
    if len(matched) < 20:
        raise ValueError("共有影片不足 20 部")

    for i in range(0, len(matched)):
        record_one = matched[i][0]
        record_two = matched[i][1]
        if record_two["制片国家/地区"] == "未提供":
            record_two["制片国家/地区"] = record_one["制片国家/地区"]

    common_rows = build_common_rows(matched)
    heat_rows = build_heat_rows(matched)
    reputation_rows = build_reputation_rows(matched)
    write_excel(
        records_one,
        records_two,
        common_rows,
        heat_rows,
        reputation_rows,
    )

    write_csv(
        os.path.join(PROCESSED_DIR, "allocine_clean.csv"),
        STANDARD_COLUMNS,
        make_standard_rows(records_one),
    )
    write_csv(
        os.path.join(PROCESSED_DIR, "rottentomatoes_clean.csv"),
        STANDARD_COLUMNS,
        make_standard_rows(records_two),
    )
    write_csv(
        os.path.join(PROCESSED_DIR, "common_movies.csv"),
        STANDARD_COLUMNS + ["数据来源"],
        common_rows,
    )

    analysis, comparison_rows, rank_rows = analyze(
        records_one,
        records_two,
        matched,
    )
    write_analysis_files(analysis, comparison_rows, rank_rows)
    checks = check_result_file()

    verification = {}
    verification["all_passed"] = True
    verification["checks"] = checks
    for i in range(0, len(checks)):
        if checks[i]["结果"] is False:
            verification["all_passed"] = False

    verification_path = os.path.join(ANALYSIS_DIR, "verification.json")
    file_obj = open(verification_path, "w", encoding="utf-8")
    try:
        json.dump(verification, file_obj, ensure_ascii=False, indent=2)
    finally:
        file_obj.close()

    if verification["all_passed"] is False:
        raise ValueError("最终文件检查失败")

    print(SOURCE_ONE + " 有效记录：" + str(len(records_one)))
    print(SOURCE_TWO + " 有效记录：" + str(len(records_two)))
    print("共有影片：" + str(len(matched)))
    print("Excel：" + EXCEL_PATH)


if __name__ == "__main__":
    main()
