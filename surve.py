# ============================================================
# 美国32只ETF每日MA250偏离率百分位及建仓监控
# 5%终点组 / 3%终点组 / 1%终点组 / 观察组
# ============================================================


import yfinance as yf
import pandas as pd
import numpy as np
import pandas_market_calendars as mcal
import time
import os
import re
from pathlib import Path
from html import escape

from tqdm.auto import tqdm
from IPython.display import display

# ============================================================
# 1. ETF分类及建仓规则
# ============================================================

# 20%开始建仓，5%完成主要建仓
GROUP_5 = {
    "XLK": "科技",
    "XLB": "材料",
    "XME": "金属矿业",
    "XHB": "住宅建筑",
    "XSD": "等权半导体",
    "IGV": "软件",
    "IYT": "运输"
}

# 15%开始建仓，3%完成主要建仓
GROUP_3 = {
    "SPY": "标普500",
    "MDY": "标普400中盘股",
    "IJR": "标普600小盘股",
    "SOXX": "半导体",
    "SMH": "半导体",
    "XLP": "必需消费",
    "XLI": "工业",
    "XLE": "能源",
    "XLU": "公用事业",
    "XLY": "可选消费",
    "XLF": "金融",
    "XLV": "医疗",
    "XLC": "通信服务",
    "XLRE": "房地产",
    "KRE": "区域银行",
    "XOP": "油气开采",
    "IBB": "生物科技",
    "XBI": "等权生物科技"
}

# 1%完成主要建仓，开始建仓分位暂未设定
GROUP_1 = {
    "OIH": "油服",
    "XRT": "零售"
}

# 仅监控，不设定建仓规则
GROUP_WATCH = {
    "URA": "铀矿",
    "ITA": "航空航天与国防",
    "KBE": "银行",
    "TAN": "太阳能",
    "GDX": "黄金矿业"
}

# ============================================================
# 2. 参数设置
# ============================================================

START_DATE = pd.Timestamp("2005-01-01")

MA_WINDOW = 250

MIN_HISTORY = 250

MAX_RETRIES = 3
INTRADAY = os.getenv('MONITOR_MODE', 'close') == 'intraday'
MANUAL = os.getenv('GITHUB_EVENT_NAME') == 'workflow_dispatch'
QUOTE_MAX_AGE_MINUTES = 30

# 建仓阈值
START_GROUP_5 = 20
END_GROUP_5 = 5

START_GROUP_3 = 15
END_GROUP_3 = 3

# 后续如确定1%组开始建仓分位，直接修改None
START_GROUP_1 = None
END_GROUP_1 = 1

# 北京时间05:05对应纽约冬令时16:05；收盘缓冲5分钟
CLOSE_BUFFER_MINUTES = 5

# 是否生成Excel
EXPORT_EXCEL = not INTRADAY

# 是否自动下载Excel
AUTO_DOWNLOAD = False

# 排序方式：
# "group" = 按分类、百分位排序
# "percentile" = 全部ETF按百分位从低到高排序
SORT_MODE = "group"

pd.set_option("display.max_rows", 100)
pd.set_option("display.max_columns", 30)
pd.set_option("display.width", 250)

# ============================================================
# 3. 合并ETF及建仓规则
# ============================================================

universe = {}

group_settings = [
    (
        GROUP_5,
        "5%终点组",
        START_GROUP_5,
        END_GROUP_5,
        1
    ),
    (
        GROUP_3,
        "3%终点组",
        START_GROUP_3,
        END_GROUP_3,
        2
    ),
    (
        GROUP_1,
        "1%终点组",
        START_GROUP_1,
        END_GROUP_1,
        3
    ),
    (
        GROUP_WATCH,
        "观察组",
        None,
        None,
        4
    )
]

for group, category, start, end, order in group_settings:

    for ticker, name in group.items():

        if ticker in universe:
            raise ValueError(f"ETF重复：{ticker}")

        universe[ticker] = {
            "name": name,
            "category": category,
            "start": start,
            "end": end,
            "order": order
        }

# 确保不包含QQQ
universe.pop("QQQ", None)

print(f"ETF监控总数量：{len(universe)}")

# ============================================================
# 4. 确定美股最新已收盘交易日
# 自动处理周末、节假日及提前收盘
# ============================================================

def get_latest_session():

    now_ny = pd.Timestamp.now(
        tz="America/New_York"
    )

    today = now_ny.date()

    calendar = mcal.get_calendar("NYSE")

    schedule = calendar.schedule(
        start_date=(
            now_ny - pd.Timedelta(days=20)
        ).date(),
        end_date=today
    )

    now_utc = now_ny.tz_convert("UTC")

    completed = schedule[
        schedule["market_close"]
        + pd.Timedelta(
            minutes=CLOSE_BUFFER_MINUTES
        )
        <= now_utc
    ]

    if completed.empty:
        raise RuntimeError(
            "无法确定最新已完成交易日"
        )

    latest = pd.Timestamp(
        completed.index[-1]
    )

    if latest.tzinfo is not None:
        latest = latest.tz_localize(None)

    return latest.normalize()


LATEST_SESSION = get_latest_session()
REPORT_SESSION = LATEST_SESSION
SESSION_OPEN = None
SESSION_CLOSE = None

if INTRADAY:
    now = pd.Timestamp.now(tz="UTC")
    today_ny = now.tz_convert("America/New_York").date()
    schedule = mcal.get_calendar("NYSE").schedule(
        start_date=today_ny, end_date=today_ny
    )
    if schedule.empty:
        print("盘中监控：今日休市，跳过")
        raise SystemExit(0)
    SESSION_OPEN = schedule["market_open"].iloc[0]
    SESSION_CLOSE = schedule["market_close"].iloc[0]
    if not (SESSION_OPEN + pd.Timedelta(minutes=5) <= now < SESSION_CLOSE):
        print("盘中监控：当前不在正常交易时段，跳过")
        raise SystemExit(0)
    REPORT_SESSION = pd.Timestamp(today_ny)
else:
    # 定时触发可能早到、延迟或重复；以实际已完成的NYSE交易日为准。
    # 若该交易日32只数据已全部发布，则不重复下载或覆盖。
    if os.getenv("GITHUB_EVENT_NAME") == "schedule":
        readme = Path("README.md")
        if readme.exists() and Path("docs/index.html").exists() and Path("docs/latest.xlsx").exists():
            previous = readme.read_text(encoding="utf-8")
            date_match = re.search(r"目标交易日：(\d{4}-\d{2}-\d{2})", previous)
            rows = re.findall(r"^\|\s*([A-Z]+)\s*\|[^|]*\|\s*(\d{4}-\d{2}-\d{2})\s*\|", previous, re.M)
            if (date_match and date_match.group(1) == str(LATEST_SESSION.date())
                and "未更新：0" in previous and "失败：0" in previous
                and len(rows) == len(universe)
                and {symbol for symbol, _ in rows} == set(universe)
                and all(date == str(LATEST_SESSION.date()) for _, date in rows)):
                print("正式收盘报告已完整更新至", LATEST_SESSION.date(), "跳过重复刷新")
                raise SystemExit(0)

print(
    f"目标交易日："
    f"{REPORT_SESSION.date()}（{'盘中参考' if INTRADAY else '正式收盘'}）"
)

# ============================================================
# 5. 清洗价格数据
# 兼容yfinance的单层及多层列名
# ============================================================

def clean_close(raw, ticker):

    if raw is None or raw.empty:
        raise ValueError("返回数据为空")

    raw = raw.copy()

    if isinstance(raw.columns, pd.MultiIndex):

        for level in range(raw.columns.nlevels):

            if ticker in raw.columns.get_level_values(level):

                raw = raw.xs(
                    ticker,
                    axis=1,
                    level=level,
                    drop_level=True
                )

                break

    if "Close" not in raw.columns:
        raise ValueError("缺少Close字段")

    close = raw["Close"]

    if isinstance(close, pd.DataFrame):

        if close.shape[1] != 1:
            raise ValueError("Close包含多个价格序列")

        close = close.iloc[:, 0]

    close = pd.to_numeric(
        close,
        errors="coerce"
    )

    close.index = pd.to_datetime(
        close.index
    )

    if close.index.tz is not None:

        close.index = close.index.tz_localize(
            None
        )

    close.index = close.index.normalize()

    close = close.sort_index()

    close = close[
        ~close.index.duplicated(keep="last")
    ]

    close = close.replace(
        [np.inf, -np.inf],
        np.nan
    ).dropna()

    close = close[close > 0]

    # 剔除尚未完成的交易日
    close = close[
        close.index <= LATEST_SESSION
    ]

    if len(close) < MA_WINDOW:

        raise ValueError(
            f"历史数据不足{MA_WINDOW}日"
        )

    return close


# ============================================================
# 6. 下载数据
# 主方法失败后自动尝试备用方法
# ============================================================

def download_history(ticker):

    errors = []

    best_close = None

    for attempt in range(MAX_RETRIES):

        # ----------------------------------------------------
        # 方法1：Ticker.history
        # ----------------------------------------------------

        try:

            raw = yf.Ticker(ticker).history(
                period="max",
                interval="1d",
                auto_adjust=True,
                actions=False,
                timeout=20
            )

            close = clean_close(raw, ticker)

            if (
                best_close is None
                or close.index[-1] > best_close.index[-1]
            ):

                best_close = close

            if close.index[-1] == LATEST_SESSION:

                return close

            errors.append(
                f"history数据未更新至目标交易日："
                f"{close.index[-1].date()}"
            )

        except Exception as e:

            errors.append(
                f"history第{attempt+1}次：{e}"
            )

        # ----------------------------------------------------
        # 方法2：yf.download
        # ----------------------------------------------------

        try:

            raw = yf.download(
                ticker,
                period="max",
                interval="1d",
                auto_adjust=True,
                progress=False,
                threads=False,
                multi_level_index=False,
                timeout=20
            )

            close = clean_close(raw, ticker)

            if (
                best_close is None
                or close.index[-1] > best_close.index[-1]
            ):

                best_close = close

            if close.index[-1] == LATEST_SESSION:

                return close

            errors.append(
                f"download数据未更新至目标交易日："
                f"{close.index[-1].date()}"
            )

        except Exception as e:

            errors.append(
                f"download第{attempt+1}次：{e}"
            )

        if attempt < MAX_RETRIES - 1:

            time.sleep(
                10 * (attempt + 1)
            )

    # 若有旧数据，仍输出历史计算结果
    # 后续不会据此发出最新建仓信号
    if best_close is not None:

        return best_close

    raise RuntimeError(
        " | ".join(errors)
    )


# ============================================================
# 7. 计算MA250偏离率及历史百分位
# ============================================================

def calculate_indicators(close):

    data = pd.DataFrame({
        "Close": close
    })

    # 使用全部可获得历史计算MA250
    # 2005年之前的数据仅用于年线预热
    data["MA250"] = (
        data["Close"]
        .rolling(MA_WINDOW)
        .mean()
    )

    data["Deviation"] = (
        data["Close"] / data["MA250"] - 1
    ) * 100

    # 2005年之后的有效偏离率参与百分位计算
    data = data.loc[
        data.index >= START_DATE
    ].copy()

    data = data.dropna(
        subset=["Deviation"]
    )

    if len(data) < MIN_HISTORY:

        raise ValueError(
            f"有效偏离率样本不足：{len(data)}"
        )

    current_deviation = float(
        data["Deviation"].iloc[-1]
    )

    # 当前偏离率在自身历史中的百分位
    percentile = float(
        (
            data["Deviation"]
            <= current_deviation
        ).mean() * 100
    )

    result = {
        "最新交易日": (
            data.index[-1]
            .strftime("%Y-%m-%d")
        ),

        "复权收盘价": float(
            data["Close"].iloc[-1]
        ),

        "MA250": float(
            data["MA250"].iloc[-1]
        ),

        "MA250偏离率%": current_deviation,

        "历史百分位%": percentile,

        "历史起始日期": (
            data.index[0]
            .strftime("%Y-%m-%d")
        ),

        "历史样本数": len(data),

        "最新日期对象": data.index[-1]
    }

    return result


# ============================================================
# 8. 判断建仓阶段
# ============================================================

def get_signal(
    percentile,
    start,
    end,
    is_latest=True
):

    if not is_latest:

        return (
            "数据未更新，暂停判断",
            "STALE"
        )

    # 观察组
    if end is None:

        return (
            "仅监控，暂无建仓规则",
            "WATCH"
        )

    # 红色：完成主要建仓区
    if percentile <= end:

        return (
            f"进入建仓完成区（≤{end}%）",
            "RED"
        )

    # 黄色：开始分批建仓区
    if (
        start is not None
        and percentile <= start
    ):

        return (
            f"进入建仓区，向{end}%分批建仓",
            "YELLOW"
        )

    # 1%组尚未设定起始分位
    if start is None:

        return (
            f"尚未达到{end}%完成区，起点待定",
            "NORMAL"
        )

    return (
        "未进入建仓区",
        "NORMAL"
    )


# ============================================================
# 9. 生成建仓规则描述
# ============================================================

def describe_rule(start, end):

    if end is None:

        return "暂无规则"

    if start is None:

        return f"起点待定 / {end}%完成"

    return (
        f"{start}%开始 / "
        f"{end}%完成"
    )


# ============================================================
# 10. 单只ETF分析
# ============================================================

def get_intraday_quote(ticker):
    raw = yf.Ticker(ticker).history(
        period="5d", interval="5m", prepost=False,
        auto_adjust=True, actions=False, timeout=20
    )
    if raw.empty or "Close" not in raw:
        raise ValueError("没有盘中5分钟行情")
    quote = raw["Close"].dropna().sort_index()
    if quote.index.tz is None:
        quote.index = quote.index.tz_localize("America/New_York")
    quote.index = quote.index.tz_convert("UTC")
    now = pd.Timestamp.now(tz="UTC")
    # 只取本交易日已完成的5分钟K线，不能用前一日或未完成K线。
    ends = quote.index + pd.Timedelta(minutes=5)
    quote = quote[(quote.index >= SESSION_OPEN) & (ends <= min(now, SESSION_CLOSE))]
    if quote.empty:
        raise ValueError("当前交易日尚无已完成的5分钟行情")
    stamp = quote.index[-1] + pd.Timedelta(minutes=5)
    price = float(quote.iloc[-1])
    if not np.isfinite(price) or price <= 0:
        raise ValueError("无效盘中价格")
    if now - stamp > pd.Timedelta(minutes=QUOTE_MAX_AGE_MINUTES):
        raise ValueError(f"盘中行情过旧：{stamp}")
    return price, stamp

def analyse_etf(ticker, config):

    close = download_history(ticker)
    quote_time = None
    if INTRADAY:
        if close.index[-1] != LATEST_SESSION:
            raise ValueError("前一交易日正式历史未更新，无法计算盘中参考值")
        price, quote_time = get_intraday_quote(ticker)
        close = close.copy()
        close.loc[REPORT_SESSION] = price
        close = close.sort_index()

    indicators = calculate_indicators(
        close
    )

    percentile = indicators[
        "历史百分位%"
    ]

    is_latest = (
        indicators["最新日期对象"]
        == REPORT_SESSION
    )

    advice, signal = get_signal(
        percentile,
        config["start"],
        config["end"],
        is_latest
    )

    row = {
        "ETF": ticker,

        "行业": config["name"],

        "最新交易日": indicators[
            "最新交易日"
        ],

        "复权收盘价": indicators[
            "复权收盘价"
        ],

        "MA250": indicators[
            "MA250"
        ],

        "MA250偏离率%": indicators[
            "MA250偏离率%"
        ],

        "历史百分位%": percentile,

        "分类": config["category"],

        "开始建仓分位": (
            f'{config["start"]}%'
            if config["start"] is not None
            else "—"
        ),

        "主要建仓终点": (
            f'{config["end"]}%'
            if config["end"] is not None
            else "—"
        ),

        "建仓规则": describe_rule(
            config["start"],
            config["end"]
        ),

        "建仓建议": advice,

        "状态": (
            "正常"
            if is_latest
            else "数据未更新"
        ),

        "历史起始日期": indicators[
            "历史起始日期"
        ],

        "历史样本数": indicators[
            "历史样本数"
        ],

        "_signal": signal,

        "_order": config["order"]
    }

    if INTRADAY:
        row["行情时间（北京时间）"] = quote_time.tz_convert("Asia/Shanghai").strftime("%Y-%m-%d %H:%M")
        row["状态"] = "盘中参考"
    return row


# ============================================================
# 11. 批量运行
# ============================================================

results = []

failed = []

for ticker, config in tqdm(
    universe.items(),
    total=len(universe),
    desc="更新美国ETF数据"
):

    try:

        row = analyse_etf(
            ticker,
            config
        )

        results.append(row)

    except Exception as e:

        failed.append({
            "ETF": ticker,
            "行业": config["name"],
            "错误原因": str(e)
        })

        # 下载失败也保留该ETF及原有规则
        results.append({

            "ETF": ticker,

            "行业": config["name"],

            "最新交易日": "—",

            "复权收盘价": np.nan,

            "MA250": np.nan,

            "MA250偏离率%": np.nan,

            "历史百分位%": np.nan,

            "分类": config["category"],

            "开始建仓分位": (
                f'{config["start"]}%'
                if config["start"] is not None
                else "—"
            ),

            "主要建仓终点": (
                f'{config["end"]}%'
                if config["end"] is not None
                else "—"
            ),

            "建仓规则": describe_rule(
                config["start"],
                config["end"]
            ),

            "建仓建议": "数据失败，暂停判断",

            "状态": "失败",

            "历史起始日期": "—",

            "历史样本数": 0,

            "_signal": "ERROR",

            "_order": config["order"]
        })

    time.sleep(0.2)

df = pd.DataFrame(results)
if INTRADAY and '行情时间（北京时间）' not in df.columns:
    df['行情时间（北京时间）'] = None

failed_df = pd.DataFrame(
    failed,
    columns=[
        "ETF",
        "行业",
        "错误原因"
    ]
)

# ============================================================
# 12. 排序
# ============================================================

if SORT_MODE == "percentile":

    df = df.sort_values(
        "历史百分位%",
        ascending=True,
        na_position="last"
    )

else:

    df = df.sort_values(
        [
            "_order",
            "历史百分位%"
        ],
        ascending=[
            True,
            True
        ],
        na_position="last"
    )

df = df.reset_index(drop=True)

# ============================================================
# 13. 颜色标记
# ============================================================

DISPLAY_COLUMNS = [
    "ETF",
    "行业",
    "最新交易日",
    "复权收盘价",
    "MA250",
    "MA250偏离率%",
    "历史百分位%",
    "分类",
    "开始建仓分位",
    "主要建仓终点",
    "建仓规则",
    "建仓建议",
    "状态"
]


if INTRADAY:
    DISPLAY_COLUMNS.insert(3, "行情时间（北京时间）")


def style_row(row):

    signal = row["_signal"]

    if signal == "RED":

        style = (
            "background-color: #FFC7CE;"
            "color: #9C0006;"
            "font-weight: bold;"
        )

    elif signal == "YELLOW":

        style = (
            "background-color: #FFEB9C;"
            "color: #705500;"
        )

    elif signal in ["ERROR", "STALE"]:

        style = (
            "background-color: #E7E6E6;"
            "color: #666666;"
        )

    else:

        style = ""

    return [style] * len(row)


def show_table(dataframe):

    if dataframe.empty:

        print("暂无符合条件的ETF")

        return

    table = dataframe[
        DISPLAY_COLUMNS + ["_signal"]
    ].copy()

    table = table.reset_index(drop=True)

    styled = (
        table.style
        .apply(
            style_row,
            axis=1
        )
        .format(
            {
                "复权收盘价": "{:.2f}",
                "MA250": "{:.3f}",
                "MA250偏离率%": "{:.2f}",
                "历史百分位%": "{:.2f}"
            },
            na_rep="—"
        )
        .hide(
            subset=["_signal"],
            axis="columns"
        )
        .hide(axis="index")
    )

    display(styled)


# ============================================================
# 14. 输出市场建仓状态摘要
# ============================================================

red_df = df[
    df["_signal"] == "RED"
].copy()

yellow_df = df[
    df["_signal"] == "YELLOW"
].copy()

watch_df = df[
    df["_signal"] == "WATCH"
].copy()

normal_df = df[
    df["_signal"] == "NORMAL"
].copy()

stale_df = df[
    df["_signal"] == "STALE"
].copy()

error_df = df[
    df["_signal"] == "ERROR"
].copy()

print("\n" + "=" * 70)
print("美国ETF每日建仓监控")
print("=" * 70)

print(f"目标交易日：{REPORT_SESSION.date()}")
print(f"监控总数量：{len(universe)}")

print(f"🔴 建仓完成区：{len(red_df)}只")
print(f"🟡 建仓区：{len(yellow_df)}只")

print(f"未进入建仓区或终点：{len(normal_df)}只")
print(f"无建仓规则：{len(watch_df)}只")

print(f"数据未更新：{len(stale_df)}只")
print(f"下载或计算失败：{len(error_df)}只")

# ============================================================
# 15. 单独显示进入建仓完成区的ETF
# ============================================================

print("\n" + "=" * 70)
print("🔴 建仓完成区")
print("=" * 70)

show_table(
    red_df.sort_values(
        "历史百分位%"
    )
)

# ============================================================
# 16. 单独显示进入建仓区的ETF
# ============================================================

print("\n" + "=" * 70)
print("🟡 建仓区")
print("=" * 70)

show_table(
    yellow_df.sort_values(
        "历史百分位%"
    )
)

# ============================================================
# 17. 全部ETF监控表
# ============================================================

print("\n" + "=" * 70)
print("全部ETF最新偏离率及建仓规则")
print("=" * 70)

show_table(df)

# ============================================================
# 18. 输出失败记录
# ============================================================

if not failed_df.empty:

    print("\n" + "=" * 70)
    print("下载或计算失败详情")
    print("=" * 70)

    display(failed_df)

# 正式收盘报告必须全部32只数据与目标日期一致。
# 任一只失败都不覆盖上一次完整报告，等待下一次调度补救。
if not INTRADAY:
    invalid = df[df["_signal"].isin(["ERROR", "STALE"]) | (df["最新交易日"] != str(LATEST_SESSION.date()))]
    if len(df) != len(universe) or not invalid.empty:
        raise RuntimeError(f"正式报告未完整更新至 {LATEST_SESSION.date()}；失败或未更新：{invalid['ETF'].tolist()}。保留上次完整报告。")

# ============================================================
# 19. 导出Excel
# 直接使用openpyxl，避免此前pandas版本冲突
# ============================================================

if EXPORT_EXCEL:

    from openpyxl import Workbook
    from openpyxl.styles import PatternFill, Font
    from openpyxl.utils import get_column_letter

    OUTPUT_FILE = str(Path("docs") / "latest.xlsx")
    Path("docs").mkdir(exist_ok=True)

    wb = Workbook()

    wb.remove(wb.active)

    EXCEL_COLUMNS = DISPLAY_COLUMNS + [
        "历史起始日期",
        "历史样本数"
    ]

    fills = {

        "RED": PatternFill(
            "solid",
            fgColor="FFC7CE"
        ),

        "YELLOW": PatternFill(
            "solid",
            fgColor="FFEB9C"
        ),

        "ERROR": PatternFill(
            "solid",
            fgColor="E7E6E6"
        ),

        "STALE": PatternFill(
            "solid",
            fgColor="E7E6E6"
        )
    }

    def excel_value(value):

        if pd.isna(value):
            return None

        if isinstance(value, np.generic):
            return value.item()

        return value

    def write_sheet(
        sheet_name,
        dataframe
    ):

        ws = wb.create_sheet(
            sheet_name
        )

        ws.append(EXCEL_COLUMNS)

        for record in dataframe.to_dict("records"):

            ws.append([

                excel_value(
                    record.get(column)
                )

                for column in EXCEL_COLUMNS
            ])

            signal = record.get(
                "_signal"
            )

            if signal in fills:

                for cell in ws[ws.max_row]:

                    cell.fill = fills[signal]

                    if signal == "RED":

                        cell.font = Font(
                            color="9C0006",
                            bold=True
                        )

                    elif signal == "YELLOW":

                        cell.font = Font(
                            color="705500"
                        )

        # 表头格式
        for cell in ws[1]:

            cell.fill = PatternFill(
                "solid",
                fgColor="243746"
            )

            cell.font = Font(
                color="FFFFFF",
                bold=True
            )

        widths = {

            "ETF": 10,

            "行业": 22,

            "最新交易日": 15,

            "复权收盘价": 15,

            "MA250": 15,

            "MA250偏离率%": 19,

            "历史百分位%": 18,

            "分类": 15,

            "开始建仓分位": 18,

            "主要建仓终点": 18,

            "建仓规则": 26,

            "建仓建议": 43,

            "状态": 18,

            "历史起始日期": 18,

            "历史样本数": 16
        }

        for column_number, header in enumerate(
            EXCEL_COLUMNS,
            start=1
        ):

            letter = get_column_letter(
                column_number
            )

            ws.column_dimensions[
                letter
            ].width = widths.get(
                header,
                15
            )

            for row_number in range(
                2,
                ws.max_row + 1
            ):

                cell = ws.cell(
                    row_number,
                    column_number
                )

                if header == "MA250":

                    cell.number_format = "0.000"

                elif header in [
                    "复权收盘价",
                    "MA250偏离率%",
                    "历史百分位%"
                ]:

                    cell.number_format = "0.00"

        ws.freeze_panes = "C2"

        ws.auto_filter.ref = ws.dimensions

    # --------------------------------------------------------
    # 分工作表保存
    # --------------------------------------------------------

    write_sheet(
        "全部ETF",
        df
    )

    write_sheet(
        "红色建仓完成区",
        red_df
    )

    write_sheet(
        "黄色建仓区",
        yellow_df
    )

    write_sheet(
        "5%终点组",
        df[
            df["分类"] == "5%终点组"
        ]
    )

    write_sheet(
        "3%终点组",
        df[
            df["分类"] == "3%终点组"
        ]
    )

    write_sheet(
        "1%终点组",
        df[
            df["分类"] == "1%终点组"
        ]
    )

    write_sheet(
        "观察组",
        df[
            df["分类"] == "观察组"
        ]
    )

    # 失败记录
    ws_failed = wb.create_sheet(
        "失败记录"
    )

    ws_failed.append(
        list(failed_df.columns)
    )

    for row in failed_df.itertuples(
        index=False,
        name=None
    ):

        ws_failed.append(
            list(row)
        )

    ws_failed.column_dimensions["A"].width = 12
    ws_failed.column_dimensions["B"].width = 22
    ws_failed.column_dimensions["C"].width = 100

    wb.save(OUTPUT_FILE)

    print(
        f"\nExcel已生成：{OUTPUT_FILE}"
    )

    if AUTO_DOWNLOAD:

        from google.colab import files

        files.download(OUTPUT_FILE)

# ============================================================
# 20. Fixed HTML and Markdown report for GitHub
# ============================================================
if df["_signal"].isin(["ERROR", "STALE"]).all():
    raise RuntimeError("所有ETF数据均失败或未更新，保留上次成功发布的报告")

out = Path("docs")
out.mkdir(exist_ok=True)
updated = pd.Timestamp.now(tz="Asia/Shanghai").strftime("%Y-%m-%d %H:%M:%S")
table = df[DISPLAY_COLUMNS + ["_signal"]].copy()
styled = (
    table.style.apply(style_row, axis=1)
    .format({
        "复权收盘价": "{:.2f}", "MA250": "{:.3f}",
        "MA250偏离率%": "{:.2f}", "历史百分位%": "{:.2f}"
    }, na_rep="—", escape="html")
    .hide(subset=["_signal"], axis="columns").hide(axis="index")
    .set_uuid("etf")
)
actions_url = "https://github.com/wuzhuowei1995-maker/americaindustries/actions/workflows/refresh.yml"
summary = (
    f"目标交易日：{REPORT_SESSION.date()} ｜ 北京时间更新：{updated} ｜ "
    f"红色：{len(red_df)} ｜ 黄色：{len(yellow_df)} ｜ "
    f"未更新：{len(stale_df)} ｜ 失败：{len(error_df)}"
)
report_title = "美国ETF盘中参考（非收盘）" if INTRADAY else "美国ETF每日建仓监控"
nav = (
    '<a href="index.html?mode=close">正式收盘报告</a> · <a href="latest.xlsx">下载正式收盘Excel</a>'
    if INTRADAY else '<a href="intraday.html">盘中参考（每30分钟计划刷新）</a> · <a href="latest.xlsx">下载Excel</a>'
)
note = (
    "盘中参考：仅使用当前交易日已完成5分钟K线，行情可能延迟；以各ETF行情时间为准，不替代正式收盘结果。"
    if INTRADAY else "正式收盘报告：全部32只ETF必须匹配最新已收盘交易日。"
)
# 盘中页面显示过期警告；固定首页只在盘中报告新鲜时自动跳转。
# 显式选择正式收盘（?mode=close）始终显示收盘表。
if INTRADAY:
    stamp_ms = int(pd.Timestamp.now(tz="UTC").timestamp() * 1000)
    close_ms = int(SESSION_CLOSE.timestamp() * 1000)
    extra_head = f'<meta name="intraday-generated" content="{stamp_ms}"><meta name="intraday-close" content="{close_ms}">'
    extra_script = f"""<script>
function checkAge() {{
  const stale = Date.now() >= {close_ms} || Date.now() - {stamp_ms} > 45*60000;
  document.getElementById('age-warning').hidden = !stale;
}}
checkAge(); setInterval(checkAge,60000);
document.addEventListener('visibilitychange',()=>{{if(!document.hidden)checkAge();}});
</script>"""
    extra_body = '<p id="age-warning" hidden style="color:#a52a2a;font-weight:bold">盘中快照已过期或已收盘，请查看正式收盘报告。</p>'
else:
    extra_head = ''
    extra_body = ''
    extra_script = """<script>
(async () => {
  if (new URLSearchParams(location.search).get('mode') === 'close') return;
  try {
    const response = await fetch('intraday.html?t='+Date.now(), {cache:'no-store'});
    if (!response.ok) return;
    const doc = new DOMParser().parseFromString(await response.text(), 'text/html');
    const generated = Number(doc.querySelector('meta[name="intraday-generated"]')?.content);
    const close = Number(doc.querySelector('meta[name="intraday-close"]')?.content);
    const now = Date.now();
    if (generated > 0 && now >= generated && now-generated <= 45*60000 && now < close) {
      location.replace('intraday.html?t='+now);
    }
  } catch (_) {}
})();
</script>"""
page = f"""<!doctype html>
<html lang="zh-CN"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>{report_title}</title>
{extra_head}
<style>
body{{font-family:system-ui,sans-serif;margin:24px;color:#243746;background:#fff}}
h1{{font-size:24px}} a{{color:#245d96}} .scroll{{overflow-x:auto}}
table{{border-collapse:collapse;font-size:14px;white-space:nowrap;width:100%}}
th,td{{padding:8px 10px;border-bottom:1px solid #ddd;text-align:right}}
th{{background:#243746;color:#fff;text-align:center;position:sticky;top:0}}
td:first-child,td:nth-child(2){{text-align:left}}
</style></head><body>
<h1>{report_title}</h1>
<p>{escape(summary)}</p>
<p>{nav} · <a href="{actions_url}">手动刷新（GitHub Actions）</a></p>
<p>{note}</p>
{extra_body}
<p>黄色：建仓区；红色：建仓完成区；灰色：失败或数据未更新。观察组无信号。</p>
<div class="scroll">{styled.to_html()}</div>
{extra_script}
</body></html>"""
(out / ("intraday.html" if INTRADAY else "index.html")).write_text(page, encoding="utf-8")
if INTRADAY:
    print("已生成独立盘中参考网页；未覆盖正式收盘报告")
    raise SystemExit(0)
# Render a compact table directly on the repository home page.
headers = ["ETF", "行业", "最新交易日", "MA250偏离率%", "历史百分位%", "建仓规则", "建仓阶段"]
lines = [
    "# 美国ETF每日建仓监控", "", summary, "",
    f"[手动刷新（Run workflow）]({actions_url}) · [下载最新Excel](docs/latest.xlsx) · [HTML报告源码](docs/index.html) · [盘中参考网页](https://wuzhuowei1995-maker.github.io/americaindustries/intraday.html)",
    "", "🟡 建仓区 · 🔴 建仓完成区 · ⚪ 未更新或失败", "",
    "| " + " | ".join(headers) + " |",
    "| " + " | ".join(["---"] * len(headers)) + " |"
]
for row in df.to_dict("records"):
    def number(key):
        v = row[key]
        return "—" if pd.isna(v) else f"{v:.2f}"
    mark = {"RED":"🔴 ", "YELLOW":"🟡 ", "ERROR":"⚪ ", "STALE":"⚪ "}.get(row["_signal"], "")
    values = [row["ETF"], row["行业"], row["最新交易日"],
              number("MA250偏离率%"), number("历史百分位%"),
              row["建仓规则"], mark + row["建仓建议"]]
    lines.append("| " + " | ".join(str(v).replace("|", "｜") for v in values) + " |")
Path("README.md").write_text("\n".join(lines) + "\n", encoding="utf-8")
print("已生成固定HTML、Excel和仓库首页")
