
from pathlib import Path

from config import settings

from modules.yahoo_00_append_files import combine_data
from modules.yahoo_01_import_data import Import_data
from modules.Yahoo_02_Manipulation import manipulation_main
from modules.Yahoo_03_Score_and_report import score_and_report_main


def main():

    # 读取配置
    CATEGORY = settings.CATEGORY
    EndDate = settings.EndDate

    PathOut = getattr(settings, "OUTPUT_DIR")/ str(CATEGORY) / str(EndDate)
    PathOut.mkdir(parents=True, exist_ok=True)
    Raw_data_Dir = getattr(settings, "Raw_data_Dir")
    TMP_PATH = Path(getattr(settings, "TMP_PATH"))

    print(f"CATEGORY: {CATEGORY}")
    print(f"EndDate: {EndDate}")


    print('-----------------append_files------------------------')
    df = combine_data(
        category=CATEGORY,
        end_date=EndDate,
        input_dir=Raw_data_Dir,
        pathOut=PathOut
    )


    print('\n\n-----------------import_data------------------------')
    process_df = Import_data(
        df=df,
        category=CATEGORY,
        end_date=EndDate,
        pathOut=PathOut
    )


    print('\n\n-----------------manipulation------------------------')
    target_df = manipulation_main(
        df=process_df,
        category=CATEGORY,
        end_date=EndDate,
        pathOut=PathOut,
        TMP_PATH=TMP_PATH
    )


    print('\n\n-----------------score_and_report------------------------')
    score_result = score_and_report_main(
        raw_data=target_df,
        close_df=df,
        pathOut=PathOut
    )


    print("=" * 60)
    print("Yahoo 数据处理项目运行完成")
    for key, value in score_result.items():
        print(f"{key}：{len(value)} 行")
    print("=" * 60)


if __name__ == "__main__":
    main()
