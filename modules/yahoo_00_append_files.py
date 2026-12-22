from pathlib import Path
import pandas as pd


def combine_data(category, end_date, input_dir, pathOut ):
    """
    读取指定目录下的所有 CSV 文件，并合并为一个 DataFrame。

    Parameters
    ----------
    category : str
        数据类别，例如 China、TSX、SnP
    end_date : str
        数据截止日期
    project_dir : Path
        项目根目录

    Returns
    -------
    pd.DataFrame
        合并后的数据
    """

    # 输入目录
    input_dir = input_dir/ f"{category}.{end_date}"
    if not input_dir.exists():
        raise FileNotFoundError(
            f"找不到数据目录：{input_dir}"
        )

    # 获取 CSV 文件，按文件名排序
    files = sorted(input_dir.glob("*.csv"))

    if not files:
        raise FileNotFoundError(
            f"目录中没有 CSV 文件：{input_dir}"
        )

    # 存放各个 CSV 的 DataFrame
    data_list = []

    print(f"正在读取csv..")
    for item_no, file_path in enumerate(files, start=1):
        data = pd.read_csv(
            file_path,
            encoding="utf_8"
        )

        # 添加编号
        data["ItemNo"] = item_no

        # 添加子类别
        data["SubCategory"] = file_path.stem

        data_list.append(data)

    # 合并
    combine = pd.concat(
        data_list,
        ignore_index=True
    )

    # 输出目录
    pathOut.mkdir(parents=True, exist_ok=True)

    # 输出 Excel
    output_file = pathOut / f"01_combine_{category}.xlsx"
    combine.to_excel(
        output_file,
        index=False
    )

    print(f"CSV 文件数量：{len(files)}")
    print(combine.head())
    print(f"合并文件已保存：{output_file}")

    return combine


