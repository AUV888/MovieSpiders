"""一键执行爬取、清洗、Excel 和图表生成。

如果已经有原始数据，可以执行：
    python run_all.py --skip-crawl
"""

import os
import subprocess
import sys


BASE_DIR = os.path.dirname(os.path.abspath(__file__))
SCRAPY_DIR = os.path.join(BASE_DIR, "movie_project")
LOG_DIR = os.path.join(BASE_DIR, "outputs", "logs")


def run_step(title, work_dir, command, log_name):
    """执行一个外部命令，并把输出写入日志文件。

    输入：title 是显示名称；work_dir 是工作目录；
          command 是命令列表；log_name 是日志文件名。
    输出：命令返回码。
    """
    if not os.path.exists(LOG_DIR):
        os.makedirs(LOG_DIR)

    log_path = os.path.join(LOG_DIR, log_name)
    print("开始执行：" + title)
    log_file = open(log_path, "wb")
    try:
        result = subprocess.call(
            command,
            cwd=work_dir,
            stdout=log_file,
            stderr=subprocess.STDOUT,
        )
    finally:
        log_file.close()
    return result


def main():
    """按固定顺序执行整个工程。"""
    skip_crawl = False
    if len(sys.argv) > 1:
        if sys.argv[1] == "--skip-crawl":
            skip_crawl = True
        else:
            print("不认识的参数：" + sys.argv[1])
            return 1

    if skip_crawl is False:
        code = run_step(
            "AlloCiné 爬虫",
            SCRAPY_DIR,
            [
                sys.executable,
                "-m",
                "scrapy",
                "crawl",
                "allocine_animation",
            ],
            "allocine_crawl.log",
        )
        if code != 0:
            print("AlloCiné 爬虫失败")
            return code

        code = run_step(
            "Rotten Tomatoes 爬虫",
            SCRAPY_DIR,
            [
                sys.executable,
                "-m",
                "scrapy",
                "crawl",
                "rottentomatoes_animation",
            ],
            "rottentomatoes_crawl.log",
        )
        if code != 0:
            print("Rotten Tomatoes 爬虫失败")
            return code

    code = run_step(
        "数据清洗、Excel 和统计",
        BASE_DIR,
        [sys.executable, "process_movies.py"],
        "process.log",
    )
    if code != 0:
        print("数据处理失败")
        return code

    code = run_step(
        "生成图表和截图",
        BASE_DIR,
        [sys.executable, "make_charts.py"],
        "assets.log",
    )
    if code != 0:
        print("图表生成失败")
        return code

    print("全部流程完成。")
    return 0


if __name__ == "__main__":
    sys.exit(main())
