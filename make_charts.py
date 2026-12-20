"""根据清洗后的数据生成图表和报告截图。

输入：
    data/processed/allocine_clean.csv
    data/processed/rottentomatoes_clean.csv
    data/processed/common_movies.csv
    outputs/analysis/analysis_results.json
    outputs/logs/*.log

输出：
    outputs/analysis/*.png
    fake_report/images/*.png
"""

import csv
import os

import matplotlib.pyplot as plt
from PIL import Image
from PIL import ImageDraw
from PIL import ImageFont


BASE_DIR = os.path.dirname(os.path.abspath(__file__))
PROCESSED_DIR = os.path.join(BASE_DIR, "data", "processed")
ANALYSIS_DIR = os.path.join(BASE_DIR, "outputs", "analysis")
LOG_DIR = os.path.join(BASE_DIR, "outputs", "logs")
REPORT_IMAGE_DIR = os.path.join(BASE_DIR, "fake_report", "images")


def read_csv(path):
    """读取 UTF-8-SIG CSV 并返回字典列表。"""
    file_obj = open(path, "r", encoding="utf-8-sig", newline="")
    try:
        reader = csv.DictReader(file_obj)
        rows = []
        for row in reader:
            rows.append(row)
        return rows
    finally:
        file_obj.close()


def to_float(value):
    """把 CSV 文本转换成浮点数。"""
    try:
        return float(value)
    except (TypeError, ValueError):
        return 0.0


def to_int(value):
    """把 CSV 文本转换成整数。"""
    try:
        return int(float(value))
    except (TypeError, ValueError):
        return 0


def setup_chinese_font():
    """设置 Matplotlib 中文字体。"""
    plt.rcParams["font.sans-serif"] = [
        "Microsoft YaHei",
        "SimHei",
        "Arial Unicode MS",
    ]
    plt.rcParams["axes.unicode_minus"] = False


def draw_rating_scatter(common_rows):
    """生成两站评分散点图。"""
    allo_scores = []
    rt_scores = []
    for row in common_rows:
        allo_scores.append(to_float(row["AlloCiné评分"]))
        rt_scores.append(to_float(row["Rotten Tomatoes评分"]))

    figure, axis = plt.subplots(figsize=(7.2, 5.4))
    axis.scatter(allo_scores, rt_scores, s=28, alpha=0.75)
    axis.plot([0, 10], [0, 10], color="#888888", linestyle="--")
    axis.set_xlim(0, 10)
    axis.set_ylim(0, 10)
    axis.set_xlabel("AlloCiné 评分（十分制）")
    axis.set_ylabel("Rotten Tomatoes 评分（十分制）")
    axis.set_title("共有动画影片的两站评分")
    axis.grid(alpha=0.2)
    figure.tight_layout()
    file_path = os.path.join(ANALYSIS_DIR, "rating_scatter.png")
    figure.savefig(file_path, dpi=180)
    plt.close(figure)
    return file_path


def draw_difference_histogram(comparison_rows):
    """生成评分差分布直方图。"""
    differences = []
    for row in comparison_rows:
        differences.append(to_float(row["差值"]))

    figure, axis = plt.subplots(figsize=(7.2, 4.6))
    axis.hist(
        differences,
        bins=16,
        color="#3A7CA5",
        edgecolor="white",
        alpha=0.9,
    )
    axis.axvline(0, color="#C84B31", linestyle="--")
    axis.set_xlabel("RT 评分 - AlloCiné 评分")
    axis.set_ylabel("影片数")
    axis.set_title("共有影片评分差分布")
    axis.grid(axis="y", alpha=0.2)
    figure.tight_layout()
    file_path = os.path.join(
        ANALYSIS_DIR,
        "rating_difference_hist.png",
    )
    figure.savefig(file_path, dpi=180)
    plt.close(figure)
    return file_path


def draw_rank_changes(rank_rows):
    """生成综合排名与单站排名变化图。"""
    x_values = []
    y_values = []
    labels = []
    count = 18
    if len(rank_rows) < count:
        count = len(rank_rows)
    for index in range(0, count):
        row = rank_rows[index]
        x_values.append(index + 1)
        y_values.append(to_int(row["名次变化"]))
        labels.append(row["片名"])

    figure, axis = plt.subplots(figsize=(9.0, 4.8))
    colors = []
    for value in y_values:
        if value >= 0:
            colors.append("#3A7CA5")
        else:
            colors.append("#C84B31")
    axis.bar(x_values, y_values, color=colors, alpha=0.88)
    axis.axhline(0, color="#555555", linewidth=0.8)
    axis.set_xticks(x_values)
    shortened = []
    for label in labels:
        if len(label) > 16:
            shortened.append(label[:16] + "…")
        else:
            shortened.append(label)
    axis.set_xticklabels(shortened, rotation=55, ha="right", fontsize=8)
    axis.set_ylabel("单站排名 - 综合排名")
    axis.set_title("名次变化最大的共有影片")
    axis.grid(axis="y", alpha=0.2)
    figure.tight_layout()
    file_path = os.path.join(ANALYSIS_DIR, "rank_changes.png")
    figure.savefig(file_path, dpi=180)
    plt.close(figure)
    return file_path


def find_font(size):
    """加载微软雅黑；缺失时回退默认字体。"""
    font_candidates = [
        "C:/Windows/Fonts/msyh.ttc",
        "C:/Windows/Fonts/simhei.ttf",
    ]
    for font_path in font_candidates:
        if os.path.exists(font_path):
            return ImageFont.truetype(font_path, size)
    return ImageFont.load_default()


def make_terminal_screenshot(log_path, output_path, title, line_count):
    """把实际爬取日志的末尾片段渲染为 PNG 执行记录。"""
    file_obj = open(log_path, "r", encoding="utf-8", errors="replace")
    try:
        lines = file_obj.readlines()
    finally:
        file_obj.close()
    selected = []
    start = len(lines) - line_count
    if start < 0:
        start = 0
    for i in range(start, len(lines)):
        selected.append(lines[i])
    cleaned = []
    for line in selected:
        cleaned.append(line.rstrip("\r\n"))

    width = 1500
    line_height = 25
    height = 80 + line_height * len(cleaned)
    image = Image.new("RGB", (width, height), "#111315")
    draw = ImageDraw.Draw(image)
    title_font = find_font(24)
    body_font = find_font(18)
    draw.rectangle((0, 0, width, 48), fill="#202427")
    draw.text((24, 12), title, font=title_font, fill="#F5F5F5")

    y_pos = 62
    for line in cleaned:
        display_line = line
        if len(display_line) > 105:
            display_line = display_line[:105] + "..."
        draw.text(
            (24, y_pos),
            display_line,
            font=body_font,
            fill="#C7F9CC",
        )
        y_pos += line_height
    image.save(output_path)
    return output_path


def make_table_screenshot(rows, output_path, title):
    """把 Excel 样式的数据表渲染为 PNG。"""
    columns = [
        "片名",
        "导演",
        "上映日期",
        "片长",
        "评分",
        "评价人数",
        "想看人数",
    ]
    sample_rows = []
    count = 12
    if len(rows) < count:
        count = len(rows)
    for i in range(0, count):
        sample_rows.append(rows[i])
    col_widths = [330, 250, 150, 90, 90, 130, 120]
    row_height = 48
    width = sum(col_widths) + 40
    height = 90 + row_height * (len(sample_rows) + 1)
    image = Image.new("RGB", (width, height), "#F3F5F7")
    draw = ImageDraw.Draw(image)
    title_font = find_font(26)
    header_font = find_font(19)
    body_font = find_font(18)
    draw.text((20, 18), title, font=title_font, fill="#1F2937")

    x_pos = 20
    y_pos = 64
    for index in range(0, len(columns)):
        column = columns[index]
        col_width = col_widths[index]
        draw.rectangle(
            (x_pos, y_pos, x_pos + col_width, y_pos + row_height),
            fill="#1F4E78",
        )
        draw.text(
            (x_pos + 8, y_pos + 13),
            column,
            font=header_font,
            fill="#FFFFFF",
        )
        x_pos += col_width

    for row_index in range(0, len(sample_rows)):
        row = sample_rows[row_index]
        y_pos = 64 + row_height * (row_index + 1)
        x_pos = 20
        background = "#FFFFFF" if row_index % 2 == 0 else "#EAF2F8"
        for col_index in range(0, len(columns)):
            column = columns[col_index]
            col_width = col_widths[col_index]
            draw.rectangle(
                (x_pos, y_pos, x_pos + col_width, y_pos + row_height),
                fill=background,
                outline="#D5DBDB",
            )
            value = str(row.get(column, ""))
            if len(value) > 20:
                value = value[:20] + "…"
            draw.text(
                (x_pos + 8, y_pos + 13),
                value,
                font=body_font,
                fill="#222222",
            )
            x_pos += col_width
    image.save(output_path)
    return output_path


def main():
    """生成全部图表和截图。"""
    setup_chinese_font()
    if not os.path.exists(ANALYSIS_DIR):
        os.makedirs(ANALYSIS_DIR)
    if not os.path.exists(REPORT_IMAGE_DIR):
        os.makedirs(REPORT_IMAGE_DIR)

    clean_one = read_csv(
        os.path.join(PROCESSED_DIR, "allocine_clean.csv")
    )
    comparison_rows = read_csv(
        os.path.join(ANALYSIS_DIR, "rating_comparison.csv")
    )
    rank_rows = read_csv(
        os.path.join(ANALYSIS_DIR, "rank_changes.csv")
    )

    chart_paths = []
    chart_paths.append(draw_rating_scatter(comparison_rows))
    chart_paths.append(draw_difference_histogram(comparison_rows))
    chart_paths.append(draw_rank_changes(rank_rows))

    image_names = [
        "rating_scatter.png",
        "rating_difference_hist.png",
        "rank_changes.png",
    ]
    for i in range(0, len(image_names)):
        source_path = os.path.join(ANALYSIS_DIR, image_names[i])
        target_path = os.path.join(REPORT_IMAGE_DIR, image_names[i])
        image = Image.open(source_path)
        image.save(target_path)

    make_terminal_screenshot(
        os.path.join(LOG_DIR, "allocine_crawl.log"),
        os.path.join(REPORT_IMAGE_DIR, "allocine_crawl.png"),
        "AlloCiné Scrapy 执行日志",
        15,
    )
    make_terminal_screenshot(
        os.path.join(LOG_DIR, "rottentomatoes_crawl.log"),
        os.path.join(REPORT_IMAGE_DIR, "rottentomatoes_crawl.png"),
        "Rotten Tomatoes Scrapy 执行日志",
        15,
    )
    make_table_screenshot(
        clean_one,
        os.path.join(REPORT_IMAGE_DIR, "excel_preview.png"),
        "影视口碑信息汇总.xlsx - AlloCiné 动画页节选",
    )

    print("图表和报告截图已生成。")


if __name__ == "__main__":
    main()
