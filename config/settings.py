from pathlib import Path

EndDate = '202610'
CATEGORY = 'TSX'  # 可选 'TSX' 'SnP' 'China' 注意大小写

# 项目根目录
PROJECT_DIR = Path(__file__).resolve().parent.parent

INPUT_DIR = PROJECT_DIR / "input"
OUTPUT_DIR = PROJECT_DIR / "output"

# raw_data
Raw_data_Dir = INPUT_DIR/ "raw_data"

# ScoreFormula
SCORE_FORMULA_DIR = INPUT_DIR/ "ScoreFormula"

TSX_PATH_TXT = SCORE_FORMULA_DIR /"TSX"  # 存放 TSX 的ScoreFormula 文件夹的路径
SnP_PATH_TXT = SCORE_FORMULA_DIR /"SnP"  # 存放 SnP 的ScoreFormula 文件夹的路径
China_PATH_TXT = SCORE_FORMULA_DIR /"China"  # 存放 China 的ScoreFormula 文件夹的路径

# sector
PATH_sector = INPUT_DIR / "sector.xlsx"

# reporting_template
PATH_reporting_template = INPUT_DIR / "reporting_template"

# decision
if CATEGORY == 'China':
    PATH_decision = INPUT_DIR / "decision.xlsx"

# 用于存放运行过程中的临时内存,选择内存大的磁盘，防止内存溢出（非最终输出路径）
TMP_PATH = Path(r"D:/")