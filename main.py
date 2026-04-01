import pandas as pd
from sqlalchemy import create_engine, text
from datetime import datetime
import logging
import os
from apscheduler.schedulers.blocking import BlockingScheduler

# =========================================
# 🧩 配置区（统一管理）
# =========================================
DB_CONFIG = {
    "host": "192.168.40.83",
    "port": 3306,
    "user": "student",
    "password": "mlbb2026",
    "database": "homework_db"
}

# 时间范围（如果后续 SQL 需要可直接用）
TIME_RANGE = {
    "start_date": "2026-03-01",
    "end_date": "2026-03-31"
}

# 文件路径
OUTPUT_EXCEL = "hero_winrate.xlsx"
LOG_FILE = "task.log"

# 飞书 Webhook（先预留）
FEISHU_WEBHOOK = "https://open.feishu.cn/your-webhook-url"

# 分析人
ANALYST = "tengfei ren"


# =========================================
# 🧾 日志初始化
# =========================================
def setup_logging():
    """
    初始化 logging（同时输出到控制台 + 文件）
    """
    logger = logging.getLogger()
    logger.setLevel(logging.INFO)

    # 防止重复添加 handler
    if logger.handlers:
        return

    formatter = logging.Formatter(
        "[%(asctime)s] [%(levelname)s] %(message)s"
    )

    # 控制台输出
    console_handler = logging.StreamHandler()
    console_handler.setFormatter(formatter)

    # 文件输出
    file_handler = logging.FileHandler(LOG_FILE, encoding="utf-8")
    file_handler.setFormatter(formatter)

    logger.addHandler(console_handler)
    logger.addHandler(file_handler)


# =========================================
# 🗄️ 数据库连接
# =========================================
def get_engine():
    """
    创建数据库连接引擎
    """
    config = DB_CONFIG

    connection_url = (
        f"mysql+pymysql://{config['user']}:{config['password']}"
        f"@{config['host']}:{config['port']}/{config['database']}"
    )

    return create_engine(connection_url)


# =========================================
# 📥 执行 SQL 查询
# =========================================
def query_sql(sql: str) -> pd.DataFrame:
    """
    执行 SQL 并返回 DataFrame
    """
    logging.info("开始执行 SQL 查询")

    engine = get_engine()

    with engine.connect() as conn:
        df = pd.read_sql(sql, conn)

    logging.info(f"SQL 查询完成，返回 {len(df)} 行数据")
    return df


# =========================================
# 📊 获取英雄统计数据
# =========================================
def get_hero_stats() -> pd.DataFrame:
    """
    从数据库获取英雄胜率统计数据
    """
    sql = """
    SELECT
        h.hero_id,
        h.hero_name,
        COUNT(*) AS total_games,
        SUM(br.is_win) AS wins
    FROM hero h
    JOIN battle_record br
        ON h.hero_id = br.hero_id
    GROUP BY h.hero_id, h.hero_name
    """

    df = query_sql(sql)

    # 计算胜率（百分比）
    df["win_rate"] = (df["wins"] / df["total_games"] * 100).round(1)

    return df


# =========================================
# 🔍 数据筛选 & 排序
# =========================================
def filter_and_sort(df: pd.DataFrame) -> pd.DataFrame:
    """
    筛选有效数据（>=30场）并按胜率排序
    """
    logging.info("开始筛选数据（>=30场）")

    df_filtered = df[df["total_games"] >= 30]
    df_sorted = df_filtered.sort_values(by="win_rate", ascending=False)

    logging.info(f"筛选后剩余 {len(df_sorted)} 条数据")
    return df_sorted


# =========================================
# 📤 导出 Excel
# =========================================
def export_to_excel(df: pd.DataFrame):
    """
    导出结果到 Excel 文件
    """
    df.to_excel(OUTPUT_EXCEL, index=False)
    logging.info(f"已导出 Excel 文件: {OUTPUT_EXCEL}")


# =========================================
# 🧾 打印统计摘要
# =========================================
def log_summary(df: pd.DataFrame):
    """
    输出统计摘要到日志
    """
    total_heroes = len(df)
    avg_winrate = df["win_rate"].mean().round(1)

    top_hero = df.iloc[0]

    logging.info("===== 统计摘要 =====")
    logging.info(f"英雄总数: {total_heroes}")
    logging.info(f"平均胜率: {avg_winrate}%")
    logging.info(
        f"最高胜率英雄: {top_hero['hero_name']} ({top_hero['win_rate']}%)"
    )
    logging.info("===================")


# =========================================
# 🧩 准备写入数据库的数据
# =========================================
def prepare_analysis_data(df: pd.DataFrame) -> pd.DataFrame:
    """
    整理数据结构以写入 analysis_log 表
    """
    logging.info("开始准备写入数据库的数据")

    df = df.copy()

    # 转换胜率为小数
    df["win_rate"] = (df["wins"] / df["total_games"]).round(4)

    df = df.rename(columns={
        "wins": "win_games"
    })

    df["analyst"] = ANALYST
    df["run_time"] = datetime.now()

    df = df[[
        "hero_id",
        "hero_name",
        "total_games",
        "win_games",
        "win_rate",
        "analyst",
        "run_time"
    ]]

    logging.info(f"准备完成，共 {len(df)} 条记录")
    return df


# =========================================
# 💾 写入数据库
# =========================================
def write_to_db(df: pd.DataFrame):
    """
    将数据写入 analysis_log 表
    """
    logging.info("开始写入数据库")

    engine = get_engine()

    df.to_sql(
        name="analysis_log",
        con=engine,
        if_exists="append",
        index=False
    )

    logging.info("数据写入完成")


# =========================================
# 📄 查询日志表
# =========================================
def print_all_logs():
    """
    查询并打印 analysis_log 表
    """
    logging.info("查询 analysis_log 表")

    engine = get_engine()
    sql = "SELECT * FROM analysis_log ORDER BY run_time DESC"

    with engine.connect() as conn:
        df = pd.read_sql(text(sql), conn)

    logging.info(f"当前共有 {len(df)} 条日志记录")
    logging.info("\n%s", df.head(20))


# =========================================
# 🚀 主流程
# =========================================
def main():
    """
    主执行流程
    """
    try:
        logging.info("========== 任务开始 ==========")

        # 1. 获取数据
        df_raw = get_hero_stats()

        # 2. 筛选排序
        df_result = filter_and_sort(df_raw)

        # 3. 导出 Excel
        export_to_excel(df_result)

        # 4. 输出摘要
        log_summary(df_result)

        # 5. 写入数据库
        df_analysis = prepare_analysis_data(df_raw)
        write_to_db(df_analysis)

        # 6. 查看日志表
        print_all_logs()

        logging.info("========== 任务完成 ==========")

    except Exception as e:
        logging.exception(f"任务执行失败: {e}")

def scheduled_job():
    """
    定时任务包装函数（用于增加日志）
    """
    logging.info("⏰ 定时任务触发，开始执行 main()")
    main()

def start_scheduler():
    """
    启动 APScheduler 定时调度
    """
    scheduler = BlockingScheduler(timezone="Asia/Shanghai")

    # 每天 09:00 执行
    scheduler.add_job(
        scheduled_job,
        trigger="cron",
        hour=9,
        minute=0,
        id="daily_job",
        replace_existing=True
    )

    logging.info("📅 调度器已启动：每天 09:00 执行任务")

    try:
        scheduler.start()
    except (KeyboardInterrupt, SystemExit):
        logging.info("调度器已停止")

# =========================================
# ▶️ 启动入口
# =========================================
if __name__ == "__main__":
    setup_logging()

    logging.info("🚀 脚本启动，先执行一次任务（用于验证）")
    main()

    # 启动定时调度（阻塞）
    start_scheduler()