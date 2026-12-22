
from pathlib import Path
import json
import math

import numpy as np
import pandas as pd

from openpyxl import load_workbook
from openpyxl.styles import Alignment


def sas_pctldef5(series, p):
    """
    SAS PCTLDEF=5 百分位计算。

    n*p 为小数：向上取整选取
    n*p 为整数：取 j 和 j+1 的平均值
    """

    x = np.sort(series.dropna())
    n = len(x)

    if n == 0:
        return np.nan

    j = n * p

    if j % 1 != 0:
        index = math.ceil(j) - 1
        return x[index]

    else:
        idx = int(j)

        if idx >= n:
            return x[-1]

        return (x[idx - 1] + x[idx]) / 2.0


def Import_data(df, category, end_date, pathOut):
    """
    对合并后的 DataFrame 进行数据处理，并输出结果。

    Parameters
    ----------
    df : pd.DataFrame
        combine_data() 返回的数据
    category : str
        数据类别
    end_date : str
        数据截止日期
    project_dir : Path
        项目根目录
    """

    df = df.copy()

    # 输出目录
    pathOut .mkdir( parents=True, exist_ok=True)
    # 子表目录
    subdir = pathOut  / "sc_investing_4_subfolders"
    subdir.mkdir( parents=True, exist_ok=True)

    # 输出文件
    output_wide_file = pathOut  / "sc_investing_4.xlsx"

    # 日期及基础变量处理
    df["Date_orig"] = df["Date"].astype(str)
    df["volume_orig"] = df["Volume"]
    df["Year"] = df["Date_orig"].str[:4]
    df["Month"] = (
        df["Date_orig"]
        .str[5:7]
        .replace("", "0")
        .astype(int)
    )

    # 生成数值型 Date：YYYYMM
    df["Date"] = (
        df["Date_orig"].str[:4]
        + df["Date_orig"].str[5:7]
    ).astype(int)

    df["record"] = np.arange(len(df)) + 1

    df["id"] = df["SubCategory"]

    df = df.rename(
        columns={
            "Adj Close": "Adj_Close"
        }
    )

    df["Close"] = df["Adj_Close"]
    df["volume"] = df["volume_orig"] / 1000
    df["Range"] = df["High"] - df["Low"]


    # China 数据特殊处理
    if category == "China":

        df["FirstDate"] = (
            df.groupby("id")["Date"]
            .transform("min")
        )

        df = df[
            df["FirstDate"] < 200801
        ].copy()


   #  选择时间轴
    if category == "TSX":

        table_time = df[
            df["SubCategory"] == "IFP.TO"
        ][["Date"]].drop_duplicates()

    elif category == "SnP":

        table_time = df[
            df["SubCategory"] == "GE"
        ][["Date"]].drop_duplicates()

    elif category == "China":

        group_dates = (
            df.groupby("SubCategory")["Date"]
            .agg(
                minDate="min",
                maxDate="max"
            )
            .reset_index()
        )

        target_stocks = group_dates[
            (group_dates["minDate"] == 199012)
            & (group_dates["maxDate"] == int(end_date))
        ]

        if not target_stocks.empty:

            item_table_time = (
                target_stocks.iloc[0]["SubCategory"]
            )

        else:

            # 挑选最小日期最早的股票
            item_table_time = (
                group_dates
                .sort_values("minDate")
                .iloc[0]["SubCategory"]
            )

        table_time = df[
            df["SubCategory"] == item_table_time
        ][["Date"]].drop_duplicates()

    else:

        raise ValueError(
            f"暂不支持 CATEGORY：{category}"
        )

    if table_time.empty:
        raise ValueError(
            f"{category} 无法生成时间轴，请检查对应的基准证券数据。"
        )

    table_time = (
        table_time
        .sort_values("Date", ascending=False)
        .reset_index(drop=True)
    )

    table_time["TimeNo"] = table_time.index + 1

    # 合并 TimeNo
    df = pd.merge(
        df,
        table_time,
        on="Date",
        how="left"
    )


    #  Range 统计
    stats = (
        df.groupby("id")["Range"]
        .agg([
            ("Range_Max", "max"),
            ("Range_Mean", "mean"),
            ("Range_Min", "min"),
            ("Range_StdDev", "std"),

            ("Range_P1", lambda x: sas_pctldef5(x, 0.01)),
            ("Range_P5", lambda x: sas_pctldef5(x, 0.05)),
            ("Range_P10", lambda x: sas_pctldef5(x, 0.10)),
            ("Range_P90", lambda x: sas_pctldef5(x, 0.90)),
            ("Range_P95", lambda x: sas_pctldef5(x, 0.95)),
            ("Range_P99", lambda x: sas_pctldef5(x, 0.99))
        ])
        .reset_index()
    )

    # 合并统计结果
    df = pd.merge(
        df,
        stats,
        on="id",
        how="left"
    )


    #  百分位指标
    df["i_range_LePct5"] = (
        (df["Range"] <= df["Range_P5"])
        & (df["Range"] > 0)
    ).astype(int)

    df["i_range_LePct10"] = (
        (df["Range"] <= df["Range_P10"])
        & (df["Range"] > 0)
    ).astype(int)

    df["i_range_GePct90"] = (
        (df["Range"] >= df["Range_P90"])
        & (df["Range"] > 0)
    ).astype(int)

    df["i_range_GePct95"] = (
        (df["Range"] >= df["Range_P95"])
        & (df["Range"] > 0)
    ).astype(int)

    df["i_range_GePct99"] = (
        (df["Range"] >= df["Range_P99"])
        & (df["Range"] > 0)
    ).astype(int)


    # 排序和编号
    df = df.sort_values(
        ["id", "Date"],
        ascending=[True, False]
    )

    df["SymbolNo"] = (
        df.groupby("id").ngroup() + 1
    )


    # 输出列顺序
    sas_column_order = [
        "Date_orig",
        "Open",
        "High",
        "Low",
        "Close",
        "Adj_Close",
        "volume_orig",
        "ItemNo",
        "SubCategory",
        "Year",
        "Month",
        "Date",
        "record",
        "id",
        "volume",
        "Range",
        "FirstDate",
        "TimeNo",
        "Range_Max",
        "Range_Mean",
        "Range_Min",
        "Range_P1",
        "Range_P5",
        "Range_P10",
        "Range_P90",
        "Range_P95",
        "Range_P99",
        "Range_StdDev",
        "i_range_LePct5",
        "i_range_LePct10",
        "i_range_GePct90",
        "i_range_GePct95",
        "i_range_GePct99",
        "SymbolNo"
    ]

    df = df[
        [
            col
            for col in sas_column_order
            if col in df.columns
        ]
    ]


    # 保存统计参数
    no_of_symbol = (
        int(df["SymbolNo"].max())
        if not df.empty
        else 0
    )

    no_of_time = (
        int(df["TimeNo"].max())
        if not df.empty
        else 0
    )


    # 输出 Excel 宽表
    df.to_excel(
        output_wide_file,
        index=False,
        engine="openpyxl"
    )

    wb = load_workbook(output_wide_file)
    ws = wb.active

    for cell in ws[1]:
        cell.alignment = Alignment(
            wrap_text=True,
            horizontal="center",
            vertical="center"
        )

    wb.save(output_wide_file)
    print(f"宽表已生成：{output_wide_file}")


    # 输出 Symbol 子表
    for symbol_no, group in df.groupby("SymbolNo"):
        sub_file_name = (
            subdir / f"data_{symbol_no}.csv"
        )

        group.to_csv(
            sub_file_name,
            index=False
        )

        if symbol_no % 50 == 0:
            print(
                f"已处理 {symbol_no} 个子表..."
            )

    print("所有子表已生成完毕")

    print(f"no_of_Symbol：{no_of_symbol}")
    print(f"no_of_Time：{no_of_time}")
    print(f"总表行数：{len(df)}")

    return df
