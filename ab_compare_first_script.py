# -*- coding: utf-8 -*-
"""
历年招生计划 A/B 目录批量对照脚本（只输出 A 文件，B 文件只参与对比）

功能说明：
1. 不使用 pandas，只使用 openpyxl。
2. A目录 = 当前年数据，例如 2025 年；
   B目录 = 最近一年历史数据，例如 2024 年。
3. 根据 Excel 文件名中包含的省份名称，自动把 A目录和 B目录下的文件配对。
   - 每个文件名最多包含一个省份名。
   - A/B 文件名里必须包含同一个省份，才会配对处理。
4. 根据配置字段合成“历年匹配key”。
5. 科类字段参与合成 key 时，会将“文科/文史”统一转换为“历史”，
   将“理科/理工”统一转换为“物理”。
6. A文件输出：
   - 在“最近二年最低分”后面插入：24_year_gt、Right_rate_24
   - 文件末尾追加：历年匹配key、record-2024
7. B文件不再保存输出文件：
   - B文件仍会被读取并在内存中生成 历年匹配key、record，用于 A 文件对比、回填和报告统计；
   - 默认只保存 A 文件结果。
8. A文件 record-2024 = A 和 B 对比结果；
   B文件 record = B 和 A 对比结果，仅用于内存统计，不输出 B 工作簿。
9. A文件中 record-2024 = matched 的数据，会回填 B 对应最低分到 24_year_gt。
10. A文件最近二年最低分 vs 24_year_gt，相等则 Right_rate_24 = 1，否则 0。
11. 比较分数时，“0”“-”“—”“空白”视为同类等同数据。
12. A输出工作簿额外新增 3 个关系明细 Sheet：
    - 一对多-最近一年
    - 多对一-最近一年
    - 多对多-最近一年
    每个 Sheet 以 A 文件为基准，输出 A 行和对应 B 行的共有表头字段；只给 A/2025 行上色，B/2024 行不上色，不插入空行。
    关系明细 Sheet 不新增 indirect 专用表单，而是在原 3 个表单里新增“匹配类型”列，区分 direct_key / indirect_key。
13. 处理完成后，会生成一个“目录匹配处理报告.xlsx”，记录哪些省份成功、哪些缺失或重复。
14. 对第一次 record 仍为 unique 的 A/B 主表数据新增 indirect_key 二次匹配：
    indirect_key 使用与“历年匹配key”相同字段合成，但“专业国标代码”只取前 4 位；
    二次匹配严格触发条件：
    - 原 record 必须是 unique；
    - indirect_key 必须非空；
    - A/B 另一个文件中也存在相同 indirect_key；
    - A/B 两侧至少有一侧存在“该行 indirect_key == 该行对应的历年匹配key”的数据。
    只有满足以上条件的 unique 行才会写入 indirect_key 并参与二次 record 逻辑；
    不满足条件的 unique 行不做二次处理，indirect_key 保持空白。
    indirect_key 二次产生的 1-N / N-1 / N-N 关系会追加进原 3 个关系明细 Sheet；
    indirect_key 二次 1 对 1 不再写 matched，主表 record 写 1-1，并追加进“一对多-最近一年”明细 Sheet。
17. A 文件 record-2024 非 unique 行，会按对应 direct_key / indirect_key 回填 B 文件“编号”到 A 文件“编号-B”；
    如果同一 key 对应 B 文件多条编号，则用英文逗号","拼接；
    当 ENABLE_COPY_B_MATCH_EXTRA_FIELDS=True 时，direct_key matched 和 indirect_key 1-1 行仍会回填 B 文件历史录取/分数/位次/征集字段到 A 文件对应的“-b”后缀字段，不覆盖 A 原字段。
15. 本版增加速度优化：indirect_key 延迟到 unique 行才计算、统计优先走内存缓存、关系明细列宽默认不自动扫描。
16. 本版按省份并行处理，默认 MAX_WORKERS=2；关系明细去掉“组内顺序”字段，只给 A/2025 行上色，不用空行隔开。

运行方式：
- 修改下方【配置区】路径后，直接运行本脚本，或在 Jupyter 中运行：
  run_compare_ab_dirs()
"""

import argparse

from openpyxl import load_workbook, Workbook
from openpyxl.utils import get_column_letter
from openpyxl.styles import PatternFill
from collections import defaultdict
from datetime import datetime, date
from copy import copy
import os
import re
import time
from concurrent.futures import ProcessPoolExecutor, as_completed

# ===================== 性能优化：常用正则预编译 =====================
_SPACE_RE = re.compile(r"\s+")
_INT_LIKE_RE = re.compile(r"[-+]?\d+(\.0+)?")
_FLOAT_LIKE_RE = re.compile(r"[-+]?\d+\.\d+")


# ===================== 配置区：只需要改这里 =====================

# A目录：当前年数据目录，例如 2025 年数据目录
A_DIR = r"/Users/bangongyi/Desktop/24年招生计划清洗/Merge/yanyaxi/25"

# B目录：最近一年历史数据目录，例如 2024 年数据目录
B_DIR = r"/Users/bangongyi/Desktop/24年招生计划清洗/Merge/yanyaxi/24"

# 输出目录：默认只输出 A 结果文件；B 文件默认不保存输出
OUTPUT_A_DIR = r"/Users/bangongyi/Desktop/24年招生计划清洗/Merge/yanyaxi/25-final-test"


OUTPUT_B_DIR = r"/Users/bangongyi/Desktop/24年招生计划清洗/Merge/yanyaxi/24-final"

# 是否保存 B 输出文件
# False = 不保存 B 结果文件，只读取 B 参与匹配、统计、回填；推荐当前需求保持 False
# True  = 保存 B 结果文件，恢复旧版行为
ENABLE_SAVE_B_OUTPUT = False

# 是否输出目录匹配处理报告.xlsx
# True  = 生成报告；False = 不生成报告文件
ENABLE_SAVE_REPORT = False

# 匹配报告输出目录
# 当 ENABLE_SAVE_REPORT=False 时，这个路径不会被使用，可以保留不改。
REPORT_OUTPUT_DIR = r"/Users/bangongyi/Desktop/24年招生计划清洗/Hc"

# None 表示使用每个 Excel 的第一个/当前活动工作表；也可以写成 "Sheet1"
SHEET_NAME = None

# 输出文件后缀
OUTPUT_SUFFIX = "-result"

# 支持的 Excel 后缀
SUPPORTED_EXTENSIONS = {".xlsx", ".xlsm"}

# key 内部拼接符，建议不要改
KEY_JOINER = "||"

# 重复数量标记模式：
# "current_other"：当前文件标 当前文件数量-对比文件数量
# 例如 A vs B 时 A标 A数量-B数量；B vs A 时 B标 B数量-A数量
COUNT_MARK_MODE = "current_other"

# 未 matched 时，Right_rate 是否直接填 0。
# 建议保持 True，避免 A最低分为空、gt也为空时，被误判为 1。
RIGHT_RATE_ONLY_WHEN_MATCHED = True

# 性能开关：关系明细 Sheet 自动列宽会扫描单元格，数据很大时建议关闭。
# False = 最快；True = 列宽更美观但更慢。
ENABLE_DETAIL_SHEET_AUTOSIZE = False

# 性能开关：是否打印每个省份的 A/B 配对文件路径。
# 文件很多时关闭可减少控制台输出开销。
PRINT_PAIR_LIST = True

# 并行处理省份数量。
# 16GB 内存机器建议 MAX_WORKERS=1 或 2；内存压力变黄/交换使用暴涨时改回 1。
MAX_WORKERS = 2

# 每次运行前是否删除旧输出列，避免重复运行后出现旧字段干扰
DELETE_OLD_OUTPUT_COLS = True

# 是否在 A 文件中生成“一对多/多对一/多对多”关系明细 Sheet
ENABLE_RELATION_DETAIL_SHEETS = True

# 新增/覆盖的列名
KEY_OUTPUT_COL = "历年匹配key"
RECORD_COL = "record"
RECORD_2024_COL = "record-2024"
OUT_24_SCORE_COL = "24_year_gt"
OUT_24_RIGHT_COL = "Right_rate_24"

# 二次间接匹配字段：只处理第一次 record 为 unique 的数据
INDIRECT_KEY_OUTPUT_COL = "indirect_key"
INDIRECT_MAJOR_CODE_LOGICAL_NAME = "专业国标代码"
INDIRECT_MAJOR_CODE_PREFIX_LEN = 4

# A文件中需要比较的字段
A_YEAR24_SCORE_ALIASES = ["最近二年最低分"]

# B文件中用于回填到 A 的最低分字段
B_LOW_SCORE_ALIASES = ["最低分", "最低分数", "投档最低分"]


# ===============================================================
# matched 行从 B 文件回填到 A 文件的扩展字段配置
# ===============================================================
# 逻辑说明：
# - 处理 A 文件 record-2024 = matched 的 direct_key 一对一数据；
# - 同时处理 indirect_key 二次匹配后 record-2024 = 1-1 的一对一数据；
# - 先按 direct_key / indirect_key 找到 B 文件唯一匹配行，再把 B 行字段值写回 A 文件。

# A matched / indirect 1-1 行：固定回填 B 文件“编号”字段到 A 输出列。
# 注意：A 文件本身已有“编号”字段，所以 B 文件编号写入“编号-B”。
# 三阶段编号已分别保存为“第一次/第二次匹配结果”，不再运行旧“编号-b”混合回填。
# 旧版回填会重新扫描 A/B、额外生成并清理大列；关闭可减少运行时间。
ENABLE_COPY_B_MATCH_ID = False
B_MATCH_ID_FIELD_ALIASES = ["编号"]
A_MATCH_ID_OUTPUT_COL = "编号-b"  # 仅内部中间列，最终输出移除

# 三阶段独立结果列（最终主表字段）
FIRST_TYPE_COL = "第一匹配类型"
FIRST_RESULT_COL = "第一次匹配结果"
SECOND_KEY_COL = "第二次匹配key"
SECOND_TYPE_COL = "第二次匹配类型"
SECOND_RESULT_COL = "第二次匹配结果"
THIRD_KEY_COL = "第三次匹配key"
THIRD_TYPE_COL = "第三次匹配类型"
THIRD_RESULT_COL = "第三次匹配结果"
THIRD_SIM_COL = "相似度"
MATCH_YEAR_COL = "匹配年份"

STAGE_OUTPUT_COLUMNS = [KEY_OUTPUT_COL, FIRST_TYPE_COL, FIRST_RESULT_COL, SECOND_KEY_COL, SECOND_TYPE_COL, SECOND_RESULT_COL, THIRD_KEY_COL, THIRD_TYPE_COL, THIRD_RESULT_COL, THIRD_SIM_COL, MATCH_YEAR_COL]


# 开关：为 True 时，额外回填 B 文件下列历史分数字段到 A 文件对应的“-b”后缀字段；
# 为 False 时，只回填“编号-B”。
ENABLE_COPY_B_MATCH_EXTRA_FIELDS = False

# B 历史字段回填到 A 文件时统一追加的后缀。
# 例如：B 的“最近一年最低分” -> A 输出列“最近一年最低分-b”。
# 这样不会覆盖 A 文件原有的同名字段。
B_MATCH_EXTRA_OUTPUT_SUFFIX = "-b"

# B 文件源字段清单。
# A 输出字段会自动变成：源字段名 + B_MATCH_EXTRA_OUTPUT_SUFFIX。
# 会写 direct_key matched 行，以及 indirect_key 二次 1-1 行；其他行不会主动清空原值。
B_MATCH_EXTRA_FIELD_NAMES = [
    "最近一年录取人数",
    "最近一年最低分",
    "最近一年最低位次",
    "最近二年录取人数",
    "最近二年最低分",
    "最近二年最低位次",
    "最近三年录取人数",
    "最近三年最低分",
    "最近三年最低位次",
    "最近一年最高分",
    "最近一年最高位次",
    "最近二年最高分",
    "最近二年最高位次",
    "最近三年最高分",
    "最近三年最高位次",
    "最近一年征集分",
    "最近二年征集分",
    "最近三年征集分",
    "组最近一年征集分",
    "组最近二年征集分",
    "组最近三年征集分",
]


def get_b_match_extra_output_col_name(field_name):
    """B 历史字段回填到 A 文件时的输出列名，统一使用 -b 后缀，避免覆盖 A 原字段。"""
    return f"{normalize_header(field_name)}{B_MATCH_EXTRA_OUTPUT_SUFFIX}"


def get_b_match_extra_output_col_names():
    """所有 B 历史字段在 A 文件中的输出列名。"""
    return [get_b_match_extra_output_col_name(field_name) for field_name in B_MATCH_EXTRA_FIELD_NAMES]

# A文件新增关系明细 Sheet
SHEET_ONE_TO_MANY_1Y = "一对多-最近一年"
SHEET_MANY_TO_ONE_1Y = "多对一-最近一年"
SHEET_MANY_TO_MANY_1Y = "多对多-最近一年"

RELATION_DETAIL_SHEETS = [
    SHEET_ONE_TO_MANY_1Y,
    SHEET_MANY_TO_ONE_1Y,
    SHEET_MANY_TO_MANY_1Y,
]

# 关系明细 Sheet 的辅助列
DETAIL_COL_RELATION_TYPE = "关系类型"
DETAIL_COL_SOURCE = "数据来源"
DETAIL_COL_MATCH_TYPE = "匹配类型"
DETAIL_COL_MATCH_KEY = "历年匹配key"
DETAIL_COL_RECORD = "record标记"
DETAIL_COL_GROUP_ORDER = "组内顺序"
MATCH_TYPE_DIRECT = "direct_key"
MATCH_TYPE_INDIRECT = "indirect_key"

# indirect_key 二次匹配如果是 1 对 1，不再写 matched，而是写 1-1；
# 同时这类 indirect_key 1-1 明细放入“一对多-最近一年”Sheet。
INDIRECT_MATCHED_RECORD_VALUE = "1-1"
INDIRECT_MATCHED_DETAIL_RELATION = "one_to_many"

# 关系明细 Sheet：只给 A/2025 行上色，B/2024 行不上色，不插入空行。
A_DETAIL_ROW_FILL_COLOR = "FFF2CC"

# key字段别名配置：左边是逻辑字段，右边是 Excel 里可能出现的列名
# 参与合成 key 的顺序就是这里的顺序。
KEY_FIELD_ALIASES = {
    "生源地": ["生源地"],
    "科类": ["科类"],
    "院校国标代码": ["院校国标代码"],
    "专业国标代码": ["专业国标代码"],
    "专业标签": ["专业标签"],
}

# 科类字段参与合成 key 时的标准化映射
SUBJECT_NORMALIZE_MAP = {
    "文科": "历史",
    "文史": "历史",
    "历史类": "历史",
    "历史": "历史",
    "理科": "物理",
    "理工": "物理",
    "物理类": "物理",
    "物理": "物理",
}

# 这些分数值比较时视为同类等同数据
SPECIAL_EQUAL_SCORE_VALUES = {"", "0", "0.0", "-", "—", "–","—","一","一"}

# 所有可能出现在文件名里的省份名称
PROVINCE_NAMES = [
    "云南",
    "河北",
    "河南",
    "宁夏",
    "青海",
    "陕西",
    "甘肃",
    "广西",
    "黑龙江",
    "湖北",
    "湖南",
    "内蒙古",
    "山东",
    "四川",
    "重庆",
    "吉林",
    "江西",
    "安徽",
    "福建",
    "广东",
    "贵州",
    "海南",
    "山西",
    "新疆",
    "西藏",
    "辽宁",
    "浙江",
    "北京",
    "江苏",
    "上海",
    "天津",
]

# 输出文件名使用：中文省份 -> 拼音。
# 说明：配对逻辑内部仍使用中文省份，保证原有排序、报告统计和业务判断不变；
#      只有最终保存到磁盘的文件名会转成英文/拼音，避免平台不支持中文文件名。
PROVINCE_TO_PINYIN = {
    # 与服务端省份拼音 key 保持一致；值用于输入文件名识别和输出文件命名。
    "北京": "beijing",
    "天津": "tianjin",
    "河北": "hebei",
    "山西": "shanxi",
    "内蒙古": "neimenggu",
    "辽宁": "liaoning",
    "吉林": "jilin",
    "黑龙江": "heilongjiang",
    "上海": "shanghai",
    "江苏": "jiangsu",
    "浙江": "zhejiang",
    "安徽": "anhui",
    "福建": "fujian",
    "江西": "jiangxi",
    "山东": "shandong",
    "河南": "henan",
    "湖北": "hubei",
    "湖南": "hunan",
    "广东": "guangdong",
    "广西": "guangxi",
    "海南": "hainan",
    "重庆": "chongqing",
    "四川": "sichuan",
    "贵州": "guizhou",
    "云南": "yunnan",
    "陕西": "sanxi",
    "甘肃": "gansu",
    "青海": "qinghai",
    "宁夏": "ningxia",
    "新疆": "xinjiang",
    "西藏": "xizang",
}

# 输入文件名支持：拼音/英文省份名 -> 中文省份。
# 例如：beijing.xlsx / 2024_hebei_result.xlsx / neimenggu.xlsx 都可以识别。
# 注意：按服务端约定，山西=shanxi，陕西=sanxi。
PROVINCE_PINYIN_TO_CN = {v: k for k, v in PROVINCE_TO_PINYIN.items()}
PROVINCE_PINYIN_TO_CN.update({
    # 兼容少量历史/别名写法；最终输出仍按 PROVINCE_TO_PINYIN。
    "neimeng": "内蒙古",
    "nei_meng_gu": "内蒙古",
    "nei-meng-gu": "内蒙古",
    "inner mongolia": "内蒙古",
    "inner_mongolia": "内蒙古",
    "innermongolia": "内蒙古",
    "guangxi": "广西",
    "ningxia": "宁夏",
    "xinjiang": "新疆",
    "xizang": "西藏",
    "tibet": "西藏",
    "shanxi": "山西",
    "sanxi": "陕西",
    "shaanxi": "陕西",  # 兼容标准拼音/历史文件名
})

# ===============================================================


# --------------------- 基础标准化工具 ---------------------

def normalize_header(value):
    """表头标准化：去掉前后空格、统一全角空格。"""
    if value is None:
        return ""
    return str(value).strip().replace("\u3000", " ")


def normalize_value(value):
    """
    普通字段值标准化：
    - None 转为空字符串
    - 数字 123.0 转为 123
    - 去掉前后空格
    - 多个空白压缩为一个空格

    性能优化：空白压缩使用预编译正则，避免在大表循环中重复编译。
    """
    if value is None:
        return ""

    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"

    if isinstance(value, int):
        return str(value)

    if isinstance(value, float):
        if value.is_integer():
            return str(int(value))
        return str(value).strip()

    if isinstance(value, (datetime, date)):
        return value.isoformat()

    s = str(value).strip().replace("\u3000", " ")
    return _SPACE_RE.sub(" ", s)

def normalize_key_field(logical_name, value):
    """key字段标准化。科类字段会额外做 文科/理科 -> 历史/物理 的转换。"""
    s = normalize_value(value)

    if logical_name == "科类":
        compact = _SPACE_RE.sub("", s)
        return SUBJECT_NORMALIZE_MAP.get(compact, s)

    return s


def normalize_score_for_compare(value):
    """
    分数比较专用标准化：
    - None / 空白 / 0 / - / — 视为同类值
    - 580.0 和 580 视为相等
    - 580分 和 580 视为相等
    """
    s = normalize_value(value)
    s = s.replace(",", "").replace("，", "").strip()

    if s.endswith("分"):
        s = s[:-1].strip()

    if s in SPECIAL_EQUAL_SCORE_VALUES:
        return "__SPECIAL_EMPTY_ZERO_MARK__"

    if _INT_LIKE_RE.fullmatch(s):
        return str(int(float(s)))

    if _FLOAT_LIKE_RE.fullmatch(s):
        return str(float(s)).rstrip("0").rstrip(".")

    return s


def score_equal(left_value, right_value):
    """分数是否相等。"""
    return normalize_score_for_compare(left_value) == normalize_score_for_compare(right_value)


def ensure_dir(path):
    if path and not os.path.exists(path):
        os.makedirs(path, exist_ok=True)


# --------------------- 目录、省份、文件配对工具 ---------------------

def is_supported_excel_file(filename):
    """
    判断是否是需要处理的 Excel 文件。

    这里额外跳过 macOS/Excel 可能产生的隐藏文件：
    - ._xxx.xlsx：macOS AppleDouble 资源文件，Finder 默认不显示，但 os.listdir 会扫到
    - .xxx.xlsx：隐藏文件
    - ~$xxx.xlsx：Excel 临时锁文件

    否则目录里肉眼看只有 1 个 xlsx，脚本可能会把 ._xxx.xlsx 也算进去，导致
    “省份文件不唯一：A文件数量=2，B文件数量=2”。
    """
    name = os.path.basename(filename)

    if not name:
        return False

    if name.startswith("~$") or name.startswith("."):
        return False

    if name.lower() in {".ds_store", "thumbs.db"}:
        return False

    ext = os.path.splitext(name)[1].lower()
    return ext in SUPPORTED_EXTENSIONS


def _normalize_filename_for_pinyin_match(filename):
    """
    文件名拼音识别专用标准化：
    - 转小写
    - 去扩展名
    - 去掉空格、下划线、短横线等非字母数字字符

    这样 hebei.xlsx / he_bei.xlsx / he-bei.xlsx 都可以识别为 hebei。
    """
    base = os.path.splitext(os.path.basename(filename))[0].lower()
    return re.sub(r"[^a-z0-9]+", "", base)


def find_province_in_filename(filename):
    """
    从文件名中识别省份。
    支持两种命名：
    1. 中文省份：重庆.xlsx、2024-河北.xlsx
    2. 拼音省份：chongqing.xlsx、2024_hebei_result.xlsx、nei_meng_gu.xlsx

    每个文件名最多允许命中一个省份；如果同时命中多个省份，会作为问题文件跳过。
    """
    name = os.path.basename(filename)

    hits = []

    # 1) 先识别中文省份名。
    for province in PROVINCE_NAMES:
        if province in name:
            hits.append(province)

    # 2) 再识别拼音/英文省份名。
    py_name = _normalize_filename_for_pinyin_match(name)
    for py, province in PROVINCE_PINYIN_TO_CN.items():
        py_key = re.sub(r"[^a-z0-9]+", "", str(py).lower())
        if py_key and py_key in py_name:
            hits.append(province)

    # 按长度去重排序：中文长省份优先；同长度按名称排序。
    hits = sorted(set(hits), key=lambda x: (-len(x), x))

    if len(hits) == 0:
        return None, []
    if len(hits) == 1:
        return hits[0], hits

    return None, hits


def _infer_province_from_input_file(file_path):
    """先从文件名识别省份；未识别时尝试最近的父目录。

    为防止错误跨省配对，识别到多个省份时返回歧义，不会擅自选其中一个。
    """
    file_path = os.path.abspath(os.path.expanduser(str(file_path)))
    province, hits = find_province_in_filename(os.path.basename(file_path))
    if province or hits:
        return province, hits

    # 支持文件名为 2024.xlsx，但所在位置为 .../河南/2024/2024.xlsx
    parent = os.path.dirname(file_path)
    for _ in range(3):
        base = os.path.basename(parent)
        province, hits = find_province_in_filename(base)
        if province or hits:
            return province, hits
        nxt = os.path.dirname(parent)
        if nxt == parent:
            break
        parent = nxt

    return None, []


def scan_dir_by_province(dir_path, dir_label):
    """扫描 Excel 单文件或文件夹，并按省份分组。

    - 输入是 .xlsx/.xlsm：仅扫描这一个文件。
    - 输入是目录：扫描目录第一层所有有效 Excel，不递归。
    - 文件名无法识别省份时，尝试从最近的上级文件夹识别。
    - 依旧要求同一个省份的 A/B 文件各唯一，不能自动跨省配对。

    返回：
        province_to_files: {省份: [文件路径, ...]}
        ignored_files: [(文件路径, 原因)]
    """
    if not dir_path:
        raise ValueError(f"{dir_label}路径为空，请填写 Excel 文件或文件夹路径")

    path = os.path.abspath(os.path.expanduser(str(dir_path)))
    if os.path.isfile(path):
        if not is_supported_excel_file(path):
            raise ValueError(f"{dir_label}不是有效的 .xlsx/.xlsm Excel 文件：{path}")
        input_files = [path]
        single_file_mode = True
    elif os.path.isdir(path):
        input_files = [
            os.path.join(path, name)
            for name in os.listdir(path)
            if os.path.isfile(os.path.join(path, name))
            and is_supported_excel_file(name)
        ]
        single_file_mode = False
    else:
        raise ValueError(f"{dir_label}路径不存在或不是 Excel 文件/文件夹：{path}")

    province_to_files = defaultdict(list)
    ignored_files = []
    for full_path in input_files:
        province, hits = _infer_province_from_input_file(full_path)
        if province:
            province_to_files[province].append(full_path)
        else:
            reason = (
                "文件名与上级目录均未识别到省份"
                if not hits
                else f"文件名/目录命中多个省份：{hits}"
            )
            if single_file_mode:
                raise ValueError(
                    f"{dir_label}无法识别省份：{full_path}；{reason}。"
                    "请在文件名或上级目录加入如‘河南’的省份名称，以避免错误跨省配对。"
                )
            ignored_files.append((full_path, reason))

    for province in province_to_files:
        province_to_files[province].sort()
    return province_to_files, ignored_files


def build_ab_pairs(a_dir, b_dir):
    """
    根据 A目录和 B目录中文件名里的省份，构建 A/B 文件对应关系。
    只处理 A目录和B目录都唯一命中的省份。
    """
    a_map, a_ignored = scan_dir_by_province(a_dir, "A目录")
    b_map, b_ignored = scan_dir_by_province(b_dir, "B目录")

    all_provinces = list(PROVINCE_NAMES)

    pairs = []
    problems = []

    # 先记录忽略文件
    for file_path, reason in a_ignored:
        problems.append({
            "省份": "",
            "状态": "A文件忽略",
            "A文件": file_path,
            "B文件": "",
            "原因": reason,
        })

    for file_path, reason in b_ignored:
        problems.append({
            "省份": "",
            "状态": "B文件忽略",
            "A文件": "",
            "B文件": file_path,
            "原因": reason,
        })

    for province in all_provinces:
        a_files = a_map.get(province, [])
        b_files = b_map.get(province, [])

        if len(a_files) == 1 and len(b_files) == 1:
            pairs.append({
                "province": province,
                "a_file": a_files[0],
                "b_file": b_files[0],
            })
            continue

        if len(a_files) == 0 and len(b_files) == 0:
            # 两边都没有的省份不算问题，避免报告太多空行
            continue

        if len(a_files) == 0:
            problems.append({
                "省份": province,
                "状态": "缺少A文件",
                "A文件": "",
                "B文件": "\n".join(b_files),
                "原因": "B目录有该省份文件，但A目录没有",
            })
            continue

        if len(b_files) == 0:
            problems.append({
                "省份": province,
                "状态": "缺少B文件",
                "A文件": "\n".join(a_files),
                "B文件": "",
                "原因": "A目录有该省份文件，但B目录没有",
            })
            continue

        if len(a_files) > 1 or len(b_files) > 1:
            problems.append({
                "省份": province,
                "状态": "省份文件不唯一",
                "A文件": "\n".join(a_files),
                "B文件": "\n".join(b_files),
                "原因": f"A文件数量={len(a_files)}，B文件数量={len(b_files)}；每个省份每个目录只能唯一对应一个文件",
            })

    return pairs, problems


# --------------------- 表头、列处理工具 ---------------------

def build_header_map(ws):
    """构建 表头名 -> 列号 的映射。重复表头只取第一个。"""
    header_map = {}
    for cell in ws[1]:
        name = normalize_header(cell.value)
        if name and name not in header_map:
            header_map[name] = cell.column
    return header_map


def find_col_by_aliases(header_map, aliases, field_desc):
    """根据别名列表查找列号，找不到则报错。"""
    for alias in aliases:
        alias = normalize_header(alias)
        if alias in header_map:
            return header_map[alias]

    raise ValueError(
        f"缺少必要字段：{field_desc}\n"
        f"可接受列名：{aliases}\n"
        f"当前表头：{list(header_map.keys())}"
    )


def resolve_key_columns(header_map):
    """根据 KEY_FIELD_ALIASES 找到 key 字段对应列号。"""
    key_cols = []
    missing = []

    for logical_name, aliases in KEY_FIELD_ALIASES.items():
        found_col = None
        for alias in aliases:
            alias = normalize_header(alias)
            if alias in header_map:
                found_col = header_map[alias]
                break

        if found_col is None:
            missing.append(f"{logical_name}（可接受列名：{aliases}）")
        else:
            key_cols.append((logical_name, found_col))

    if missing:
        raise ValueError("缺少必要key字段：\n" + "\n".join(missing))

    return key_cols


def delete_columns_by_headers(ws, header_names):
    """按表头删除列。为避免列号变化，必须从右往左删。"""
    if not header_names:
        return

    targets = {normalize_header(name) for name in header_names}
    cols_to_delete = []

    for cell in ws[1]:
        name = normalize_header(cell.value)
        if name in targets:
            cols_to_delete.append(cell.column)

    for col_idx in sorted(cols_to_delete, reverse=True):
        ws.delete_cols(col_idx, 1)


def copy_header_style(src_cell, dst_cell):
    """复制表头样式。"""
    if src_cell.has_style:
        dst_cell.font = copy(src_cell.font)
        dst_cell.fill = copy(src_cell.fill)
        dst_cell.border = copy(src_cell.border)
        dst_cell.alignment = copy(src_cell.alignment)
        dst_cell.number_format = src_cell.number_format
        dst_cell.protection = copy(src_cell.protection)


def insert_columns_after(ws, after_col_idx, new_headers):
    """
    在指定列后插入多个新列，并写入表头。
    返回：{表头名: 列号}
    """
    ws.insert_cols(after_col_idx + 1, amount=len(new_headers))

    result = {}
    src_header_cell = ws.cell(row=1, column=after_col_idx)
    src_width = ws.column_dimensions[get_column_letter(after_col_idx)].width

    for offset, header in enumerate(new_headers, start=1):
        col_idx = after_col_idx + offset
        cell = ws.cell(row=1, column=col_idx, value=header)
        copy_header_style(src_header_cell, cell)

        col_letter = get_column_letter(col_idx)
        ws.column_dimensions[col_letter].width = max(src_width or 12, len(header) + 4)
        result[header] = col_idx

    return result


def append_columns(ws, headers):
    """在最后追加多个输出列。返回：{表头名: 列号}"""
    result = {}
    start_col = ws.max_column + 1

    src_header_cell = ws.cell(row=1, column=ws.max_column)
    src_width = ws.column_dimensions[get_column_letter(ws.max_column)].width

    for i, header in enumerate(headers):
        col_idx = start_col + i
        cell = ws.cell(row=1, column=col_idx, value=header)
        copy_header_style(src_header_cell, cell)

        col_letter = get_column_letter(col_idx)
        ws.column_dimensions[col_letter].width = max(src_width or 12, len(header) + 4)
        result[header] = col_idx

    return result


def ensure_columns_at_end(ws, headers):
    """确保一批列存在；已存在则复用，不存在则追加到最后。返回：{表头名: 列号}"""
    result = {}
    header_map = build_header_map(ws)

    for header in headers:
        header = normalize_header(header)
        if not header:
            continue

        if header in header_map:
            result[header] = header_map[header]
            continue

        appended = append_columns(ws, [header])
        header_map = build_header_map(ws)
        result[header] = appended[header]

    return result


def find_optional_col_by_aliases(header_map, aliases):
    """根据别名列表查找列号；找不到返回 None，不抛错。"""
    for alias in aliases:
        alias = normalize_header(alias)
        if alias in header_map:
            return header_map[alias]
    return None


def prepare_a_columns(ws):
    """准备 A 文件输出列：24_year_gt、Right_rate_24、历年匹配key、record-2024、indirect_key。"""
    generated_cols = [
        OUT_24_SCORE_COL,
        OUT_24_RIGHT_COL,
        KEY_OUTPUT_COL,
        RECORD_2024_COL,
        RECORD_COL,
        INDIRECT_KEY_OUTPUT_COL,
    ] + STAGE_OUTPUT_COLUMNS
    # “编号-B”和历史字段“-b”列属于本脚本生成字段；A 原有“编号”和原历史字段不删除。
    if A_MATCH_ID_OUTPUT_COL and normalize_header(A_MATCH_ID_OUTPUT_COL) not in {"编号"}:
        generated_cols.append(A_MATCH_ID_OUTPUT_COL)
    if ENABLE_COPY_B_MATCH_EXTRA_FIELDS:
        generated_cols.extend(get_b_match_extra_output_col_names())

    if DELETE_OLD_OUTPUT_COLS:
        delete_columns_by_headers(ws, generated_cols)

    header_map = build_header_map(ws)
    a_24_score_col = find_col_by_aliases(header_map, A_YEAR24_SCORE_ALIASES, "A文件最近二年最低分字段")
    insert_columns_after(ws, a_24_score_col, [OUT_24_SCORE_COL, OUT_24_RIGHT_COL])

    # indirect_key 放在 record 后面，避免改变原 record 字段相对位置。
    append_columns(ws, STAGE_OUTPUT_COLUMNS + [RECORD_2024_COL, INDIRECT_KEY_OUTPUT_COL])

    # matched 行从 B 文件回填到 A 文件的扩展输出列。
    # 编号列默认始终准备；历史字段由 ENABLE_COPY_B_MATCH_EXTRA_FIELDS 开关控制。
    matched_copy_cols = []
    if ENABLE_COPY_B_MATCH_ID and A_MATCH_ID_OUTPUT_COL:
        matched_copy_cols.append(A_MATCH_ID_OUTPUT_COL)
    if ENABLE_COPY_B_MATCH_EXTRA_FIELDS:
        matched_copy_cols.extend(get_b_match_extra_output_col_names())
    ensure_columns_at_end(ws, matched_copy_cols)


def prepare_b_columns(ws):
    """准备 B 文件输出列：历年匹配key、record、indirect_key。"""
    generated_cols = [
        KEY_OUTPUT_COL,
        RECORD_COL,
        RECORD_2024_COL,
        OUT_24_SCORE_COL,
        OUT_24_RIGHT_COL,
        INDIRECT_KEY_OUTPUT_COL,
    ]

    if DELETE_OLD_OUTPUT_COLS:
        delete_columns_by_headers(ws, generated_cols)

    # indirect_key 放在 record 后面，避免改变原 record 字段相对位置。
    append_columns(ws, [KEY_OUTPUT_COL, RECORD_COL, INDIRECT_KEY_OUTPUT_COL])


# --------------------- key 扫描和 record 逻辑 ---------------------

def make_match_key(ws, row_idx, key_cols):
    """根据配置字段合成历年匹配key。保留旧接口，便于外部调用。"""
    parts = [
        normalize_key_field(logical_name, ws.cell(row=row_idx, column=col_idx).value)
        for logical_name, col_idx in key_cols
    ]

    # 如果 key 的所有字段都为空，返回空 key，避免大量空行被误判 matched
    if not any(parts):
        return ""

    return KEY_JOINER.join(parts)


def make_match_key_from_row(row_cells, key_cols):
    """
    根据 iter_rows 返回的 Cell 元组合成 key。

    性能优化：原版每行每字段都 ws.cell(...) 随机访问；这里改为一次按行读取，
    对几万行、多字段 key 的文件会明显减少 openpyxl 单元格访问开销。
    """
    parts = []
    for logical_name, col_idx in key_cols:
        idx0 = col_idx - 1
        value = row_cells[idx0].value if idx0 < len(row_cells) else None
        parts.append(normalize_key_field(logical_name, value))

    if not any(parts):
        return ""
    return KEY_JOINER.join(parts)


def normalize_indirect_key_field(logical_name, value):
    """
    indirect_key 字段标准化。

    逻辑和“历年匹配key”一致，唯一差异是：
    专业国标代码只取标准化后的前 4 位字符参与合成。
    """
    s = normalize_key_field(logical_name, value)
    if logical_name == INDIRECT_MAJOR_CODE_LOGICAL_NAME:
        return s[:INDIRECT_MAJOR_CODE_PREFIX_LEN]
    return s


def make_indirect_key_from_row(row_cells, key_cols):
    """根据 iter_rows 返回的 Cell 元组合成 indirect_key。"""
    parts = []
    for logical_name, col_idx in key_cols:
        idx0 = col_idx - 1
        value = row_cells[idx0].value if idx0 < len(row_cells) else None
        parts.append(normalize_indirect_key_field(logical_name, value))

    if not any(parts):
        return ""
    return KEY_JOINER.join(parts)


def make_indirect_key_from_ws_row(ws, row_idx, key_cols):
    """
    只针对需要二次匹配的原 unique 行，按行号合成 indirect_key。

    性能优化点：
    旧版在首次扫描时给所有行都计算 indirect_key；
    新版先完成 direct_key 匹配，只对原 record=unique 的行计算 indirect_key。
    如果 matched/重复行占比较高，这一步会明显减少计算量。
    """
    ws_cell = ws.cell
    parts = []
    for logical_name, col_idx in key_cols:
        parts.append(normalize_indirect_key_field(logical_name, ws_cell(row=row_idx, column=col_idx).value))
    if not any(parts):
        return ""
    return KEY_JOINER.join(parts)


def scan_keys_fast(ws, key_cols):
    """
    按行快速扫描 direct key。

    性能优化：
    - 首轮只生成“历年匹配key”；
    - 不再为所有行预先生成 indirect_key；
    - indirect_key 延迟到原 record=unique 后再按需计算。
    """
    rows = []
    counts = defaultdict(int)
    key_by_row = {}

    max_key_col = max(col_idx for _logical_name, col_idx in key_cols)
    for row_idx, row_cells in enumerate(
        ws.iter_rows(min_row=2, max_row=ws.max_row, max_col=max_key_col),
        start=2,
    ):
        key = make_match_key_from_row(row_cells, key_cols)
        rows.append((row_idx, key))
        key_by_row[row_idx] = key
        if key:
            counts[key] += 1

    unique_row_by_key = {}
    for row_idx, key in rows:
        if key and counts.get(key, 0) == 1:
            unique_row_by_key[key] = row_idx

    return rows, counts, unique_row_by_key, key_by_row


def load_and_scan(filepath, file_label, file_kind):
    """
    加载 Excel，准备输出列，并扫描 key。
    file_kind: "A" / "B"
    """
    print(f"读取 {file_label}：{filepath}")

    wb = load_workbook(filepath)
    ws = wb[SHEET_NAME] if SHEET_NAME else wb.active

    if file_kind == "A":
        prepare_a_columns(ws)
    elif file_kind == "B":
        prepare_b_columns(ws)
    else:
        raise ValueError(f"file_kind 只能是 A/B，当前值：{file_kind}")

    header_map = build_header_map(ws)
    key_cols = resolve_key_columns(header_map)

    rows, counts, unique_row_by_key, key_by_row = scan_keys_fast(ws, key_cols)

    print(
        f"{file_label} 扫描完成：数据行 {len(rows)} 行，"
        f"非空key {sum(counts.values())} 行，去重key {len(counts)} 个，唯一key {len(unique_row_by_key)} 个"
    )

    return {
        "label": file_label,
        "kind": file_kind,
        "filepath": filepath,
        "wb": wb,
        "ws": ws,
        "header_map": header_map,
        "key_cols": key_cols,
        "rows": rows,
        "counts": counts,
        "unique_row_by_key": unique_row_by_key,
        "key_by_row": key_by_row,
    }

def get_record_value(key, current_counts, other_counts):
    """根据 key 在当前文件和对比文件中的数量生成 record。"""
    if not key:
        return "unique"

    current_n = current_counts.get(key, 0)
    other_n = other_counts.get(key, 0)

    if other_n == 0:
        return "unique"

    if current_n == 1 and other_n == 1:
        return "matched"

    if COUNT_MARK_MODE == "current_other":
        return f"{current_n}-{other_n}"

    return f"{current_n}-{other_n}"


def write_b_key_and_record(b_data, a_data):
    """写入 B 文件的 历年匹配key 和 record。record 是 B vs A。"""
    ws = b_data["ws"]
    header_map = b_data.get("header_map") or build_header_map(ws)

    key_col = find_col_by_aliases(header_map, [KEY_OUTPUT_COL], "B文件输出key字段")
    record_col = find_col_by_aliases(header_map, [RECORD_COL], "B文件输出record字段")

    b_counts = b_data["counts"]
    a_counts = a_data["counts"]

    stats = defaultdict(int)
    record_by_row = {}
    ws_cell = ws.cell

    for row_idx, key in b_data["rows"]:
        record = get_record_value(key, b_counts, a_counts)
        ws_cell(row=row_idx, column=key_col, value=key)
        ws_cell(row=row_idx, column=record_col, value=record)
        record_by_row[row_idx] = record
        stats[record] += 1

    b_data["record_by_row"] = record_by_row
    return stats


def write_a_outputs(a_data, b_data):
    """
    写入 A 文件：
    - 24_year_gt / Right_rate_24
    - 历年匹配key / record-2024
    - 对 record-2024 = matched 的 direct_key 一对一数据，从 B 文件回填“编号-B”以及可选历史字段-b
    """
    a_ws = a_data["ws"]
    b_ws = b_data["ws"]

    a_header = a_data.get("header_map") or build_header_map(a_ws)
    b_header = b_data.get("header_map") or build_header_map(b_ws)

    a_24_src_score_col = find_col_by_aliases(a_header, A_YEAR24_SCORE_ALIASES, "A文件最近二年最低分字段")
    a_24_gt_col = find_col_by_aliases(a_header, [OUT_24_SCORE_COL], f"A文件输出字段 {OUT_24_SCORE_COL}")
    a_24_right_col = find_col_by_aliases(a_header, [OUT_24_RIGHT_COL], f"A文件输出字段 {OUT_24_RIGHT_COL}")
    a_key_col = find_col_by_aliases(a_header, [KEY_OUTPUT_COL], f"A文件输出字段 {KEY_OUTPUT_COL}")
    a_record_2024_col = find_col_by_aliases(a_header, [RECORD_2024_COL], f"A文件输出字段 {RECORD_2024_COL}")

    b_low_score_col = find_col_by_aliases(b_header, B_LOW_SCORE_ALIASES, "B文件最低分字段")

    # matched 行从 B 文件回填到 A 文件：编号-B + 可选历史字段-b。
    # 这里不把字段缺失当成致命错误，避免单个历史字段缺失导致整省失败；会在控制台打印 WARN。
    a_match_id_col = None
    b_match_id_col = None
    if ENABLE_COPY_B_MATCH_ID and A_MATCH_ID_OUTPUT_COL:
        a_match_id_col = find_optional_col_by_aliases(a_header, [A_MATCH_ID_OUTPUT_COL])
        b_match_id_col = find_optional_col_by_aliases(b_header, B_MATCH_ID_FIELD_ALIASES)
        if a_match_id_col is None:
            print(f"[WARN] A文件缺少编号-B输出列：{A_MATCH_ID_OUTPUT_COL}，已跳过编号回填")
        if b_match_id_col is None:
            print(f"[WARN] B文件缺少编号字段：{B_MATCH_ID_FIELD_ALIASES}，已跳过编号回填")

    extra_copy_pairs = []
    missing_extra_in_a = []
    missing_extra_in_b = []
    if ENABLE_COPY_B_MATCH_EXTRA_FIELDS:
        for field_name in B_MATCH_EXTRA_FIELD_NAMES:
            output_col_name = get_b_match_extra_output_col_name(field_name)
            a_col = find_optional_col_by_aliases(a_header, [output_col_name])
            b_col = find_optional_col_by_aliases(b_header, [field_name])
            if a_col is None:
                missing_extra_in_a.append(output_col_name)
                continue
            if b_col is None:
                missing_extra_in_b.append(field_name)
                continue
            extra_copy_pairs.append((field_name, output_col_name, a_col, b_col))

        if missing_extra_in_a:
            print("[WARN] A文件缺少以下历史字段-b输出列，已跳过：" + "、".join(missing_extra_in_a[:20]))
            if len(missing_extra_in_a) > 20:
                print(f"[WARN] A文件其余缺失历史字段-b {len(missing_extra_in_a) - 20} 个未展开")
        if missing_extra_in_b:
            print("[WARN] B文件缺少以下历史字段，已跳过：" + "、".join(missing_extra_in_b[:20]))
            if len(missing_extra_in_b) > 20:
                print(f"[WARN] B文件其余缺失历史字段 {len(missing_extra_in_b) - 20} 个未展开")

    a_counts = a_data["counts"]
    b_counts = b_data["counts"]
    b_unique_row = b_data["unique_row_by_key"]

    # 性能优化：B 唯一 key 的最低分先缓存，避免 A 每行 matched 时再随机访问 B 单元格。
    b_score_by_key = {
        key: b_ws.cell(row=b_row_idx, column=b_low_score_col).value
        for key, b_row_idx in b_unique_row.items()
    }

    # direct_key matched 只可能是一对一，因此直接从 b_unique_row 取对应 B 行。
    b_row_by_matched_key = b_unique_row

    # 首轮单独保存类型与候选历史编号，后续二次匹配不会覆盖。
    first_type_col = find_col_by_aliases(a_header, [FIRST_TYPE_COL], FIRST_TYPE_COL)
    first_result_col = find_col_by_aliases(a_header, [FIRST_RESULT_COL], FIRST_RESULT_COL)
    b_id_col_for_stage = find_optional_col_by_aliases(b_header, B_MATCH_ID_FIELD_ALIASES)
    b_direct_ids = build_b_id_join_map(b_ws, b_data['rows'], b_id_col_for_stage) if b_id_col_for_stage else {}

    stats_2024 = defaultdict(int)
    right_24_stats = defaultdict(int)
    record_by_row = {}
    right_24_by_row = {}
    a_cell = a_ws.cell
    b_cell = b_ws.cell

    matched_id_copy_count = 0
    matched_extra_row_count = 0
    matched_extra_cell_count = 0

    for row_idx, key in a_data["rows"]:
        record_2024 = get_record_value(key, a_counts, b_counts)

        a_cell(row=row_idx, column=a_key_col, value=key)
        a_cell(row=row_idx, column=a_record_2024_col, value=record_2024)
        a_cell(row=row_idx, column=first_type_col, value=record_2024)
        a_cell(row=row_idx, column=first_result_col, value=b_direct_ids.get(key, ''))

        record_by_row[row_idx] = record_2024
        stats_2024[record_2024] += 1

        b_score_value = ""
        if record_2024 == "matched" and key in b_score_by_key:
            b_row_idx = b_row_by_matched_key.get(key)

            b_score_value = b_score_by_key[key]
            a_cell(row=row_idx, column=a_24_gt_col, value=b_score_value)

            # 注意：Right_rate_24 必须先使用 A 文件原始“最近二年最低分”计算。
            # 因为下面可选回填字段里可能包含“最近二年最低分”，如果先回填会影响正确率判断。
            a_score_value = a_cell(row=row_idx, column=a_24_src_score_col).value
            right_value = 1 if score_equal(a_score_value, b_score_value) else 0

            # 编号字段：A record-2024 = matched 时，从对应 B 行回填到“编号-B”。
            if b_row_idx and a_match_id_col and b_match_id_col:
                a_cell(row=row_idx, column=a_match_id_col, value=b_cell(row=b_row_idx, column=b_match_id_col).value)
                matched_id_copy_count += 1

            # 可选历史字段：开关为 True 时，从对应 B 行回填到 A 的 “字段名-b” 输出列，不覆盖 A 原字段。
            if b_row_idx and extra_copy_pairs:
                copied_this_row = 0
                for _field_name, _output_col_name, a_col, b_col in extra_copy_pairs:
                    a_cell(row=row_idx, column=a_col, value=b_cell(row=b_row_idx, column=b_col).value)
                    copied_this_row += 1
                if copied_this_row:
                    matched_extra_row_count += 1
                    matched_extra_cell_count += copied_this_row
        else:
            a_cell(row=row_idx, column=a_24_gt_col, value="")
            right_value = 0 if RIGHT_RATE_ONLY_WHEN_MATCHED else int(
                score_equal(a_cell(row=row_idx, column=a_24_src_score_col).value, b_score_value)
            )

        a_cell(row=row_idx, column=a_24_right_col, value=right_value)
        right_24_by_row[row_idx] = right_value
        right_24_stats[right_value] += 1

    a_data["record_by_row"] = record_by_row
    a_data["right_24_by_row"] = right_24_by_row
    a_data["matched_b_copy_stats"] = {
        "direct_id_copy_count": matched_id_copy_count,
        "indirect_id_copy_count": 0,
        "id_copy_count": matched_id_copy_count,
        "direct_extra_row_count": matched_extra_row_count,
        "indirect_extra_row_count": 0,
        "extra_row_count": matched_extra_row_count,
        "direct_extra_cell_count": matched_extra_cell_count,
        "indirect_extra_cell_count": 0,
        "extra_cell_count": matched_extra_cell_count,
        "extra_field_count": len(extra_copy_pairs),
    }

    if ENABLE_COPY_B_MATCH_ID:
        print(f"A direct_key matched 行回填 B 编号到 {A_MATCH_ID_OUTPUT_COL} 完成：{matched_id_copy_count} 行")
    if ENABLE_COPY_B_MATCH_EXTRA_FIELDS:
        print(
            f"A direct_key matched 行回填 B 历史字段-b 完成：{matched_extra_row_count} 行，"
            f"字段数 {len(extra_copy_pairs)} 个，单元格写入 {matched_extra_cell_count} 个"
        )

    return stats_2024, right_24_stats


# --------------------- unique 数据 indirect_key 二次匹配逻辑 ---------------------

def build_indirect_unique_runtime(data):
    """
    只取第一次 record 为 unique 的主表数据，构建 indirect_key 计数。

    性能优化：
    - 旧版首次扫描时已经为所有行计算 indirect_key；
    - 新版这里只给原 record=unique 的行计算 indirect_key；
    - 大量 matched / 重复数据不会再重复做 indirect_key 计算。
    """
    ws = data["ws"]
    key_cols = data["key_cols"]
    record_by_row = data.get("record_by_row", {})
    exact_key_by_row = data.get("key_by_row") or {row_idx: key for row_idx, key in data.get("rows", [])}

    rows = []
    counts = defaultdict(int)
    row_to_indirect_key = {}
    row_to_exact_key = {}
    exact_same_indirect_keys = set()

    for row_idx, _exact_key in data.get("rows", []):
        if record_by_row.get(row_idx) != "unique":
            continue

        exact_key = exact_key_by_row.get(row_idx, "")
        indirect_key = make_indirect_key_from_ws_row(ws, row_idx, key_cols)

        rows.append((row_idx, indirect_key))
        row_to_indirect_key[row_idx] = indirect_key
        row_to_exact_key[row_idx] = exact_key

        if indirect_key:
            counts[indirect_key] += 1
            if exact_key and indirect_key == exact_key:
                exact_same_indirect_keys.add(indirect_key)

    unique_row_by_key = {}
    for row_idx, indirect_key in rows:
        if indirect_key and counts.get(indirect_key, 0) == 1:
            unique_row_by_key[indirect_key] = row_idx

    return {
        "rows": rows,
        "counts": counts,
        "unique_row_by_key": unique_row_by_key,
        "row_to_indirect_key": row_to_indirect_key,
        "row_to_exact_key": row_to_exact_key,
        "exact_same_indirect_keys": exact_same_indirect_keys,
    }


def build_allowed_indirect_keys(a_runtime, b_runtime):
    """
    计算允许执行二次匹配的 indirect_key 集合。

    新增触发条件：
    1) indirect_key 非空；
    2) A/B 两侧原 unique 数据中均存在该 indirect_key；
    3) A/B 两侧至少有一侧存在：同一行 indirect_key == 该行对应的历年匹配key。

    这样可以避免两个 6 位专业国标代码仅因前 4 位相同就被粗放匹配；
    只有当至少一侧本身就是 4 位层级 key（即 indirect_key 与历年匹配key 相同）时，
    才触发二次 record 逻辑。
    """
    a_keys = {k for k in a_runtime.get("counts", {}) if k}
    b_keys = {k for k in b_runtime.get("counts", {}) if k}
    common_keys = a_keys & b_keys

    trigger_keys = (
        set(a_runtime.get("exact_same_indirect_keys", set()))
        | set(b_runtime.get("exact_same_indirect_keys", set()))
    )

    return common_keys & trigger_keys


def filter_indirect_runtime(runtime, allowed_keys):
    """
    按 allowed_keys 过滤 indirect runtime。

    filtered runtime 用于：
    - 二次 record 计算
    - indirect_key 关系明细 Sheet 追加
    - 给主表写入 indirect_key

    不在 allowed_keys 中的原 unique 行不做二次处理，indirect_key 保持空白。
    """
    allowed_keys = set(allowed_keys or [])
    rows = [(row_idx, key) for row_idx, key in runtime.get("rows", []) if key in allowed_keys]

    counts = defaultdict(int)
    row_to_indirect_key = {}
    row_to_exact_key = {}

    source_row_to_exact = runtime.get("row_to_exact_key", {})
    for row_idx, key in rows:
        row_to_indirect_key[row_idx] = key
        row_to_exact_key[row_idx] = source_row_to_exact.get(row_idx, "")
        if key:
            counts[key] += 1

    unique_row_by_key = {}
    for row_idx, key in rows:
        if key and counts.get(key, 0) == 1:
            unique_row_by_key[key] = row_idx

    return {
        "rows": rows,
        "counts": counts,
        "unique_row_by_key": unique_row_by_key,
        "row_to_indirect_key": row_to_indirect_key,
        "row_to_exact_key": row_to_exact_key,
        "exact_same_indirect_keys": set(runtime.get("exact_same_indirect_keys", set())) & allowed_keys,
    }

def collect_column_stats(data, col_name):
    """按输出字段收集统计，用于二次匹配后刷新报告统计。"""
    # 性能优化：record / Right_rate 运行期已经有字典缓存，优先从缓存统计，避免再扫工作表单元格。
    if col_name in {RECORD_2024_COL, RECORD_COL} and "record_by_row" in data:
        stats = defaultdict(int)
        for value in data["record_by_row"].values():
            stats[value] += 1
        return stats

    if col_name == OUT_24_RIGHT_COL and "right_24_by_row" in data:
        stats = defaultdict(int)
        for value in data["right_24_by_row"].values():
            stats[value] += 1
        return stats

    ws = data["ws"]
    header_map = data.get("header_map") or build_header_map(ws)
    col_idx = find_col_by_aliases(header_map, [col_name], f"输出字段 {col_name}")
    stats = defaultdict(int)
    ws_cell = ws.cell
    for row_idx, _key in data["rows"]:
        stats[ws_cell(row=row_idx, column=col_idx).value] += 1
    return stats


def apply_indirect_unique_matching(a_data, b_data):
    """
    对第一次 record 为 unique 的 A/B 主表数据做二次间接匹配。

    indirect_key 合成字段与“历年匹配key”相同，但“专业国标代码”只取前 4 位。
    二次匹配 record 生成逻辑：
    - 对方没有：unique
    - 当前=1 且对方=1：主表 record 写 1-1，不再写 matched
    - 其他：当前数量-对方数量

    若二次结果不再是 unique，则直接更新原 record 字段：
    - A：更新 record-2024；如果二次 1 对 1，同时按原逻辑回填 24_year_gt 和 Right_rate_24
    - B：更新 record
    indirect_key 只写入满足严格触发条件的原 unique 行；
    不满足触发条件的 unique 行不做二次处理，indirect_key 保持空白。
    """
    a_ws = a_data["ws"]
    b_ws = b_data["ws"]

    a_header = a_data.get("header_map") or build_header_map(a_ws)
    b_header = b_data.get("header_map") or build_header_map(b_ws)

    a_indirect_col = find_col_by_aliases(a_header, [INDIRECT_KEY_OUTPUT_COL], f"A文件输出字段 {INDIRECT_KEY_OUTPUT_COL}")
    b_indirect_col = find_col_by_aliases(b_header, [INDIRECT_KEY_OUTPUT_COL], f"B文件输出字段 {INDIRECT_KEY_OUTPUT_COL}")
    a_record_col = find_col_by_aliases(a_header, [RECORD_2024_COL], f"A文件输出字段 {RECORD_2024_COL}")
    b_record_col = find_col_by_aliases(b_header, [RECORD_COL], f"B文件输出字段 {RECORD_COL}")
    stage2_key_col = find_col_by_aliases(a_header, [SECOND_KEY_COL], SECOND_KEY_COL)
    stage2_type_col = find_col_by_aliases(a_header, [SECOND_TYPE_COL], SECOND_TYPE_COL)
    stage2_result_col = find_col_by_aliases(a_header, [SECOND_RESULT_COL], SECOND_RESULT_COL)
    a_24_src_score_col = find_col_by_aliases(a_header, A_YEAR24_SCORE_ALIASES, "A文件最近二年最低分字段")
    a_24_gt_col = find_col_by_aliases(a_header, [OUT_24_SCORE_COL], f"A文件输出字段 {OUT_24_SCORE_COL}")
    a_24_right_col = find_col_by_aliases(a_header, [OUT_24_RIGHT_COL], f"A文件输出字段 {OUT_24_RIGHT_COL}")
    b_low_score_col = find_col_by_aliases(b_header, B_LOW_SCORE_ALIASES, "B文件最低分字段")

    # indirect_key 二次 1-1 行同样回填 B 编号-B + 可选历史字段-b。
    # 字段缺失不作为致命错误，避免个别字段缺失导致整省失败。
    a_match_id_col = None
    b_match_id_col = None
    if ENABLE_COPY_B_MATCH_ID and A_MATCH_ID_OUTPUT_COL:
        a_match_id_col = find_optional_col_by_aliases(a_header, [A_MATCH_ID_OUTPUT_COL])
        b_match_id_col = find_optional_col_by_aliases(b_header, B_MATCH_ID_FIELD_ALIASES)
        if a_match_id_col is None:
            print(f"[WARN] A文件缺少编号-B输出列：{A_MATCH_ID_OUTPUT_COL}，已跳过 indirect 1-1 编号回填")
        if b_match_id_col is None:
            print(f"[WARN] B文件缺少编号字段：{B_MATCH_ID_FIELD_ALIASES}，已跳过 indirect 1-1 编号回填")

    extra_copy_pairs = []
    missing_extra_in_a = []
    missing_extra_in_b = []
    if ENABLE_COPY_B_MATCH_EXTRA_FIELDS:
        for field_name in B_MATCH_EXTRA_FIELD_NAMES:
            output_col_name = get_b_match_extra_output_col_name(field_name)
            a_col = find_optional_col_by_aliases(a_header, [output_col_name])
            b_col = find_optional_col_by_aliases(b_header, [field_name])
            if a_col is None:
                missing_extra_in_a.append(output_col_name)
                continue
            if b_col is None:
                missing_extra_in_b.append(field_name)
                continue
            extra_copy_pairs.append((field_name, output_col_name, a_col, b_col))

        if missing_extra_in_a:
            print("[WARN] A文件缺少以下历史字段-b输出列，indirect 1-1 已跳过：" + "、".join(missing_extra_in_a[:20]))
            if len(missing_extra_in_a) > 20:
                print(f"[WARN] A文件其余缺失历史字段-b {len(missing_extra_in_a) - 20} 个未展开")
        if missing_extra_in_b:
            print("[WARN] B文件缺少以下历史字段，indirect 1-1 已跳过：" + "、".join(missing_extra_in_b[:20]))
            if len(missing_extra_in_b) > 20:
                print(f"[WARN] B文件其余缺失历史字段 {len(missing_extra_in_b) - 20} 个未展开")

    a_runtime_full = build_indirect_unique_runtime(a_data)
    b_runtime_full = build_indirect_unique_runtime(b_data)

    allowed_indirect_keys = build_allowed_indirect_keys(a_runtime_full, b_runtime_full)

    # filtered runtime 才参与二次 record 计算、主表 indirect_key 写入和关系明细 Sheet 追加。
    # 不满足 allowed_indirect_keys 的原 unique 行保持 indirect_key 空白，不进入二次处理。
    a_runtime = filter_indirect_runtime(a_runtime_full, allowed_indirect_keys)
    b_runtime = filter_indirect_runtime(b_runtime_full, allowed_indirect_keys)

    # 保存“通过触发条件的原 unique 行” indirect 分组快照，供关系明细 Sheet 追加 indirect_key 关系使用。
    # 注意：后面会更新 record_by_row，不能在关系明细阶段再重新筛选 unique。
    a_data["indirect_runtime"] = a_runtime
    b_data["indirect_runtime"] = b_runtime
    a_data["indirect_runtime_full"] = a_runtime_full
    b_data["indirect_runtime_full"] = b_runtime_full
    a_data["allowed_indirect_keys"] = allowed_indirect_keys
    b_data["allowed_indirect_keys"] = allowed_indirect_keys

    a_indirect_counts = a_runtime["counts"]
    b_indirect_counts = b_runtime["counts"]
    a_unique_row_by_indirect = a_runtime["unique_row_by_key"]
    b_unique_row_by_indirect = b_runtime["unique_row_by_key"]

    a_record_by_row = a_data.setdefault("record_by_row", {})
    b_record_by_row = b_data.setdefault("record_by_row", {})
    a_right_24_by_row = a_data.setdefault("right_24_by_row", {})

    # 性能优化：默认 DELETE_OLD_OUTPUT_COLS=True 时，indirect_key 是新列，不需要再逐行清空。
    # 只有用户关闭 DELETE_OLD_OUTPUT_COLS 时，才清理旧值，避免旧结果残留。
    if not DELETE_OLD_OUTPUT_COLS:
        for row_idx, _key in a_data["rows"]:
            a_ws.cell(row=row_idx, column=a_indirect_col, value="")
        for row_idx, _key in b_data["rows"]:
            b_ws.cell(row=row_idx, column=b_indirect_col, value="")

    # 第二轮只取被严格触发条件允许的 B 候选，避免混入首轮的编号。
    b_stage2_id_col = find_optional_col_by_aliases(b_header, B_MATCH_ID_FIELD_ALIASES)
    b_stage2_ids = build_b_id_join_map(b_ws, b_runtime['rows'], b_stage2_id_col) if b_stage2_id_col else {}

    b_score_by_indirect_key = {
        indirect_key: b_ws.cell(row=b_row_idx, column=b_low_score_col).value
        for indirect_key, b_row_idx in b_unique_row_by_indirect.items()
    }

    a_changed = 0
    b_changed = 0
    a_indirect_matched = 0
    b_indirect_matched = 0
    indirect_id_copy_count = 0
    indirect_extra_row_count = 0
    indirect_extra_cell_count = 0

    # 只给满足严格触发条件的原 unique 行写入 indirect_key。
    # 不满足条件的 unique 行不写 indirect_key，也不会更新 record。
    for row_idx, indirect_key in a_runtime["rows"]:
        a_ws.cell(row=row_idx, column=a_indirect_col, value=indirect_key)
        a_ws.cell(row=row_idx, column=stage2_key_col, value=indirect_key)
        stage2_record = get_record_value(indirect_key, a_indirect_counts, b_indirect_counts)
        a_ws.cell(row=row_idx, column=stage2_type_col, value=stage2_record)
        a_ws.cell(row=row_idx, column=stage2_result_col, value=b_stage2_ids.get(indirect_key, ''))
    for row_idx, indirect_key in b_runtime["rows"]:
        b_ws.cell(row=row_idx, column=b_indirect_col, value=indirect_key)

    # A：仅处理原 record-2024 = unique 且 indirect_key 通过触发条件的行
    for row_idx, indirect_key in a_runtime["rows"]:
        new_record = get_record_value(indirect_key, a_indirect_counts, b_indirect_counts)

        if new_record != "unique":
            output_record = INDIRECT_MATCHED_RECORD_VALUE if new_record == "matched" else new_record
            a_ws.cell(row=row_idx, column=a_record_col, value=output_record)
            a_record_by_row[row_idx] = output_record
            a_changed += 1

            if new_record == "matched" and indirect_key in b_score_by_indirect_key:
                b_row_idx = b_unique_row_by_indirect.get(indirect_key)
                b_score_value = b_score_by_indirect_key[indirect_key]
                a_ws.cell(row=row_idx, column=a_24_gt_col, value=b_score_value)

                # 注意：Right_rate_24 必须先使用 A 文件当前“最近二年最低分”计算。
                # 因为下面可选回填字段里可能包含“最近二年最低分”，如果先回填会影响正确率判断。
                a_score_value = a_ws.cell(row=row_idx, column=a_24_src_score_col).value
                right_value = 1 if score_equal(a_score_value, b_score_value) else 0
                a_ws.cell(row=row_idx, column=a_24_right_col, value=right_value)
                a_right_24_by_row[row_idx] = right_value

                # indirect_key 二次 1-1：同样把 B 编号回填到 A 的“编号-B”。
                if b_row_idx and a_match_id_col and b_match_id_col:
                    a_ws.cell(row=row_idx, column=a_match_id_col, value=b_ws.cell(row=b_row_idx, column=b_match_id_col).value)
                    indirect_id_copy_count += 1

                # indirect_key 二次 1-1：开关为 True 时，同样回填 B 历史字段到 A 的 “字段名-b” 输出列，不覆盖 A 原字段。
                if b_row_idx and extra_copy_pairs:
                    copied_this_row = 0
                    for _field_name, _output_col_name, a_col, b_col in extra_copy_pairs:
                        a_ws.cell(row=row_idx, column=a_col, value=b_ws.cell(row=b_row_idx, column=b_col).value)
                        copied_this_row += 1
                    if copied_this_row:
                        indirect_extra_row_count += 1
                        indirect_extra_cell_count += copied_this_row

                a_indirect_matched += 1
            else:
                # 非 one-to-one 的间接关系只更新 record，不做分数回填。
                a_ws.cell(row=row_idx, column=a_24_gt_col, value="")
                a_ws.cell(row=row_idx, column=a_24_right_col, value=0)
                a_right_24_by_row[row_idx] = 0

    # B：仅处理原 record = unique 且 indirect_key 通过触发条件的行
    for row_idx, indirect_key in b_runtime["rows"]:
        new_record = get_record_value(indirect_key, b_indirect_counts, a_indirect_counts)

        if new_record != "unique":
            output_record = INDIRECT_MATCHED_RECORD_VALUE if new_record == "matched" else new_record
            b_ws.cell(row=row_idx, column=b_record_col, value=output_record)
            b_record_by_row[row_idx] = output_record
            b_changed += 1
            if new_record == "matched":
                b_indirect_matched += 1

    # 合并 direct_key matched 与 indirect_key 1-1 的 B 字段回填统计。
    matched_copy_stats = a_data.setdefault("matched_b_copy_stats", {})
    matched_copy_stats["indirect_id_copy_count"] = matched_copy_stats.get("indirect_id_copy_count", 0) + indirect_id_copy_count
    matched_copy_stats["indirect_extra_row_count"] = matched_copy_stats.get("indirect_extra_row_count", 0) + indirect_extra_row_count
    matched_copy_stats["indirect_extra_cell_count"] = matched_copy_stats.get("indirect_extra_cell_count", 0) + indirect_extra_cell_count

    direct_id_count = matched_copy_stats.get("direct_id_copy_count", matched_copy_stats.get("id_copy_count", 0))
    direct_extra_row_count = matched_copy_stats.get("direct_extra_row_count", matched_copy_stats.get("extra_row_count", 0))
    direct_extra_cell_count = matched_copy_stats.get("direct_extra_cell_count", matched_copy_stats.get("extra_cell_count", 0))

    matched_copy_stats["id_copy_count"] = direct_id_count + matched_copy_stats.get("indirect_id_copy_count", 0)
    matched_copy_stats["extra_row_count"] = direct_extra_row_count + matched_copy_stats.get("indirect_extra_row_count", 0)
    matched_copy_stats["extra_cell_count"] = direct_extra_cell_count + matched_copy_stats.get("indirect_extra_cell_count", 0)

    if ENABLE_COPY_B_MATCH_ID:
        print(f"A indirect_key 1-1 行回填 B 编号到 {A_MATCH_ID_OUTPUT_COL} 完成：{indirect_id_copy_count} 行")
    if ENABLE_COPY_B_MATCH_EXTRA_FIELDS:
        print(
            f"A indirect_key 1-1 行回填 B 历史字段-b 完成：{indirect_extra_row_count} 行，"
            f"字段数 {len(extra_copy_pairs)} 个，单元格写入 {indirect_extra_cell_count} 个"
        )

    print("\nunique 数据 indirect_key 二次匹配完成：")
    print(f"  A 原 unique 行数：{len(a_runtime_full['rows'])}，通过严格触发条件行数：{len(a_runtime['rows'])}，未触发行数：{len(a_runtime_full['rows']) - len(a_runtime['rows'])}，record-2024 更新：{a_changed}，间接 matched：{a_indirect_matched}")
    print(f"  B 原 unique 行数：{len(b_runtime_full['rows'])}，通过严格触发条件行数：{len(b_runtime['rows'])}，未触发行数：{len(b_runtime_full['rows']) - len(b_runtime['rows'])}，record 更新：{b_changed}，间接 matched：{b_indirect_matched}")
    print(f"  通过严格触发条件的 indirect_key 数：{len(allowed_indirect_keys)}")

    return {
        "a_unique_rows": len(a_runtime_full["rows"]),
        "b_unique_rows": len(b_runtime_full["rows"]),
        "a_trigger_rows": len(a_runtime["rows"]),
        "b_trigger_rows": len(b_runtime["rows"]),
        "a_not_trigger_rows": len(a_runtime_full["rows"]) - len(a_runtime["rows"]),
        "b_not_trigger_rows": len(b_runtime_full["rows"]) - len(b_runtime["rows"]),
        "trigger_indirect_keys": len(allowed_indirect_keys),
        "a_changed": a_changed,
        "b_changed": b_changed,
        "a_indirect_matched": a_indirect_matched,
        "b_indirect_matched": b_indirect_matched,
    }




def join_b_id_values(values):
    """
    将同一个 key 对应的 B 文件多条“编号”合并成一个字符串。

    规则：
    - 空值跳过；
    - 按 B 文件原始行顺序保留；
    - 重复编号只保留第一次；
    - 多个编号用英文逗号 "," 连接。
    """
    result = []
    seen = set()

    for value in values:
        text = normalize_value(value)
        if not text:
            continue
        if text in seen:
            continue
        seen.add(text)
        result.append(text)

    return ",".join(result)


def build_b_id_join_map(ws, row_key_pairs, b_id_col):
    """构建 key -> B编号拼接值。row_key_pairs 可以是 direct rows，也可以是 indirect_runtime rows。"""
    grouped_values = defaultdict(list)
    ws_cell = ws.cell

    for row_idx, key in row_key_pairs or []:
        if not key:
            continue
        grouped_values[key].append(ws_cell(row=row_idx, column=b_id_col).value)

    result = {}
    for key, values in grouped_values.items():
        joined = join_b_id_values(values)
        if joined:
            result[key] = joined

    return result


def fill_a_non_unique_record_b_ids(a_data, b_data):
    """
    对 A 输出文件最终 record-2024 非 unique 的行，统一回填“编号-B”。

    逻辑：
    - direct_key 产生的 matched / 1-N / N-1 / N-N：按“历年匹配key”找 B 文件所有同 key 行的编号；
    - indirect_key 二次产生的 1-1 / 1-N / N-1 / N-N：按该行 indirect_key 找 B 文件 indirect_runtime 中同 key 行的编号；
    - 多个 B 编号用英文逗号 "," 拼接；
    - record-2024 = unique 的行清空“编号-B”，避免重复运行残留旧值。
    """
    if not ENABLE_COPY_B_MATCH_ID or not A_MATCH_ID_OUTPUT_COL:
        return {
            "non_unique_id_copy_count": 0,
            "non_unique_multi_id_count": 0,
            "non_unique_id_empty_count": 0,
        }

    a_ws = a_data["ws"]
    b_ws = b_data["ws"]
    a_header = a_data.get("header_map") or build_header_map(a_ws)
    b_header = b_data.get("header_map") or build_header_map(b_ws)

    a_match_id_col = find_optional_col_by_aliases(a_header, [A_MATCH_ID_OUTPUT_COL])
    b_match_id_col = find_optional_col_by_aliases(b_header, B_MATCH_ID_FIELD_ALIASES)

    if a_match_id_col is None:
        print(f"[WARN] A文件缺少编号-B输出列：{A_MATCH_ID_OUTPUT_COL}，已跳过 record非unique 编号回填")
        return {
            "non_unique_id_copy_count": 0,
            "non_unique_multi_id_count": 0,
            "non_unique_id_empty_count": 0,
        }

    # 先清空整列，防止 DELETE_OLD_OUTPUT_COLS=False 或重复运行时残留旧编号。
    for row_idx, _key in a_data.get("rows", []):
        a_ws.cell(row=row_idx, column=a_match_id_col, value="")

    if b_match_id_col is None:
        print(f"[WARN] B文件缺少编号字段：{B_MATCH_ID_FIELD_ALIASES}，已跳过 record非unique 编号回填")
        return {
            "non_unique_id_copy_count": 0,
            "non_unique_multi_id_count": 0,
            "non_unique_id_empty_count": 0,
        }

    direct_b_id_by_key = build_b_id_join_map(
        b_ws,
        b_data.get("rows", []),
        b_match_id_col,
    )

    b_indirect_runtime = b_data.get("indirect_runtime") or {}
    indirect_b_id_by_key = build_b_id_join_map(
        b_ws,
        b_indirect_runtime.get("rows", []),
        b_match_id_col,
    )

    a_indirect_runtime = a_data.get("indirect_runtime") or {}
    a_row_to_indirect_key = a_indirect_runtime.get("row_to_indirect_key", {}) or {}
    a_key_by_row = a_data.get("key_by_row") or {row_idx: key for row_idx, key in a_data.get("rows", [])}
    record_by_row = a_data.get("record_by_row", {}) or {}

    copy_count = 0
    multi_id_count = 0
    empty_count = 0
    a_cell = a_ws.cell

    for row_idx, direct_key in a_data.get("rows", []):
        record_value = normalize_value(record_by_row.get(row_idx, ""))
        if not record_value or record_value == "unique":
            continue

        indirect_key = a_row_to_indirect_key.get(row_idx, "")
        if indirect_key:
            joined_ids = indirect_b_id_by_key.get(indirect_key, "")
        else:
            joined_ids = direct_b_id_by_key.get(a_key_by_row.get(row_idx, direct_key), "")

        if joined_ids:
            a_cell(row=row_idx, column=a_match_id_col, value=joined_ids)
            copy_count += 1
            if "," in joined_ids:
                multi_id_count += 1
        else:
            empty_count += 1

    matched_copy_stats = a_data.setdefault("matched_b_copy_stats", {})
    matched_copy_stats["non_unique_id_copy_count"] = copy_count
    matched_copy_stats["non_unique_multi_id_count"] = multi_id_count
    matched_copy_stats["non_unique_id_empty_count"] = empty_count

    # 兼容旧报告字段：原来的 matched及1-1 编号回填行数现在升级为“record非unique 编号回填行数”。
    matched_copy_stats["id_copy_count"] = copy_count

    print(
        f"A record-2024 非 unique 行回填 B 编号到 {A_MATCH_ID_OUTPUT_COL} 完成："
        f"{copy_count} 行；其中多编号拼接 {multi_id_count} 行；无可回填编号 {empty_count} 行"
    )

    return {
        "non_unique_id_copy_count": copy_count,
        "non_unique_multi_id_count": multi_id_count,
        "non_unique_id_empty_count": empty_count,
    }

# --------------------- A文件关系明细 Sheet ---------------------

# 关系明细 Sheet：只给 A/2025 行上色，B/2024 行不上色；不用空行隔开；去掉“组内顺序”字段。
_A_DETAIL_ROW_FILL = PatternFill(fill_type="solid", fgColor=A_DETAIL_ROW_FILL_COLOR)


def remove_sheets_if_exists(wb, sheet_names):
    """删除已存在的关系明细 Sheet，避免重复运行时内容叠加。"""
    for name in sheet_names:
        if name in wb.sheetnames:
            ws = wb[name]
            wb.remove(ws)


def build_rows_by_key_from_pairs(row_key_pairs):
    """构建 key -> [row_idx, ...]，只保留非空 key。"""
    result = defaultdict(list)
    for row_idx, key in row_key_pairs:
        if key:
            result[key].append(row_idx)
    return result


def build_rows_by_key(data):
    """构建 direct key -> [row_idx, ...]，只保留非空 key。"""
    return build_rows_by_key_from_pairs(data["rows"])


def get_ordered_keys_from_pairs(row_key_pairs):
    """按 A 文件原始行顺序返回去重后的非空 key。"""
    ordered_keys = []
    seen_keys = set()
    for _row_idx, key in row_key_pairs:
        if not key or key in seen_keys:
            continue
        seen_keys.add(key)
        ordered_keys.append(key)
    return ordered_keys


def get_ordered_headers(ws):
    """按原始顺序读取表头；空表头跳过；重复表头只保留第一次。"""
    headers = []
    seen = set()
    for cell in ws[1]:
        name = normalize_header(cell.value)
        if not name:
            continue
        if name in seen:
            continue
        headers.append(name)
        seen.add(name)
    return headers


def get_common_headers_for_detail(a_ws, b_ws):
    """
    获取 A 与 B 共有表头字段。
    只输出共有字段，避免把 A 独有的 24_year_gt / record-2024 等输出字段混入 B 行。
    """
    a_headers = get_ordered_headers(a_ws)
    b_headers = set(get_ordered_headers(b_ws))

    exclude = {
        KEY_OUTPUT_COL,
        RECORD_COL,
        RECORD_2024_COL,
        OUT_24_SCORE_COL,
        OUT_24_RIGHT_COL,
        INDIRECT_KEY_OUTPUT_COL,
        DETAIL_COL_MATCH_TYPE,
        DETAIL_COL_MATCH_KEY,
        DETAIL_COL_RECORD,
        DETAIL_COL_GROUP_ORDER,
        DETAIL_COL_RELATION_TYPE,
        DETAIL_COL_SOURCE,
    }

    return [h for h in a_headers if h in b_headers and h not in exclude]


def classify_relation_by_counts(a_count, b_count):
    """
    以 A 文件为基准判断关系类型。
    - 一对多：A = 1，B > 1
    - 多对一：A > 1，B = 1
    - 多对多：A > 1，B > 1
    """
    if a_count == 1 and b_count > 1:
        return "one_to_many"
    if a_count > 1 and b_count == 1:
        return "many_to_one"
    if a_count > 1 and b_count > 1:
        return "many_to_many"
    return ""


def create_detail_sheets(a_wb, common_headers):
    """
    创建 3 个关系明细 Sheet，并写入表头。
    不新增 indirect 专用表单，只在原 3 个表单里保留“匹配类型”列：
    - direct_key：第一次“历年匹配key”产生的关系
    - indirect_key：原 unique 行二次 indirect_key 产生的关系

    注意：
    - 去掉“组内顺序”字段；
    - 不插入空行，避免 Excel 筛选区域被空行截断；
    - 只给 A/2025 行上色，B/2024 行不上色。
    """
    remove_sheets_if_exists(a_wb, RELATION_DETAIL_SHEETS)

    sheet_map = {}
    for sheet_name in RELATION_DETAIL_SHEETS:
        ws = a_wb.create_sheet(sheet_name)
        headers = [
            DETAIL_COL_MATCH_TYPE,
            DETAIL_COL_MATCH_KEY,
            DETAIL_COL_RECORD,
        ] + common_headers

        ws.append(headers)
        ws.freeze_panes = "A2"

        # 设置完整筛选范围。后续写完数据后会再次刷新 auto_filter.ref。
        if ws.max_row >= 1 and ws.max_column >= 1:
            ws.auto_filter.ref = ws.dimensions

        for col_idx, header in enumerate(headers, start=1):
            width = max(12, min(45, len(str(header)) + 4))
            ws.column_dimensions[get_column_letter(col_idx)].width = width

        sheet_map[sheet_name] = ws

    return sheet_map


def apply_fill_to_row(ws, row_idx, fill):
    """给指定行整行填充颜色。只在 A/2025 行调用。"""
    if fill is None:
        return
    for col_idx in range(1, ws.max_column + 1):
        ws.cell(row=row_idx, column=col_idx).fill = fill


def append_detail_row_fast(
    detail_ws,
    match_type,
    key,
    record_value,
    cached_common_values,
    row_fill=None,
):
    """向关系明细 Sheet 追加一行，并可选择给该行填充颜色。"""
    detail_ws.append([match_type, key, record_value] + cached_common_values)
    if row_fill is not None:
        apply_fill_to_row(detail_ws, detail_ws.max_row, row_fill)


def build_record_cache(ws, row_indices, record_col):
    """缓存 record 字段，避免关系明细写入时重复 ws.cell 读取。"""
    return {row_idx: ws.cell(row=row_idx, column=record_col).value for row_idx in row_indices}


def build_common_value_cache(ws, row_indices, common_col_indices):
    """缓存关系明细需要输出的共有字段值。"""
    cache = {}
    ws_cell = ws.cell
    for row_idx in row_indices:
        cache[row_idx] = [
            ws_cell(row=row_idx, column=col_idx).value if col_idx else None
            for col_idx in common_col_indices
        ]
    return cache


def build_relation_runtime_cache(a_data, b_data, common_headers, match_type):
    """
    为关系明细 Sheet 准备缓存。

    match_type = direct_key：使用第一次“历年匹配key”的 rows/counts。
    match_type = indirect_key：只使用第一次 record=unique 的行形成的 indirect_runtime。
    """
    a_ws = a_data["ws"]
    b_ws = b_data["ws"]

    a_header = a_data.get("header_map") or build_header_map(a_ws)
    b_header = b_data.get("header_map") or build_header_map(b_ws)

    a_record_col = find_col_by_aliases(a_header, [RECORD_2024_COL], f"A文件字段 {RECORD_2024_COL}")
    b_record_col = find_col_by_aliases(b_header, [RECORD_COL], f"B文件字段 {RECORD_COL}")

    if match_type == MATCH_TYPE_INDIRECT:
        a_runtime = a_data.get("indirect_runtime") or {"rows": [], "counts": defaultdict(int)}
        b_runtime = b_data.get("indirect_runtime") or {"rows": [], "counts": defaultdict(int)}
        a_row_key_pairs = a_runtime.get("rows", [])
        b_row_key_pairs = b_runtime.get("rows", [])
        a_counts = a_runtime.get("counts", defaultdict(int))
        b_counts = b_runtime.get("counts", defaultdict(int))
    else:
        a_row_key_pairs = a_data["rows"]
        b_row_key_pairs = b_data["rows"]
        a_counts = a_data["counts"]
        b_counts = b_data["counts"]

    a_rows_by_key = build_rows_by_key_from_pairs(a_row_key_pairs)
    b_rows_by_key = build_rows_by_key_from_pairs(b_row_key_pairs)
    ordered_keys = get_ordered_keys_from_pairs(a_row_key_pairs)

    a_row_indices = [row_idx for rows in a_rows_by_key.values() for row_idx in rows]
    b_row_indices = [row_idx for rows in b_rows_by_key.values() for row_idx in rows]

    a_common_cols = [a_header.get(header) for header in common_headers]
    b_common_cols = [b_header.get(header) for header in common_headers]

    return {
        "match_type": match_type,
        "a_rows_by_key": a_rows_by_key,
        "b_rows_by_key": b_rows_by_key,
        "ordered_keys": ordered_keys,
        "a_counts": a_counts,
        "b_counts": b_counts,
        "a_record_cache": build_record_cache(a_ws, a_row_indices, a_record_col),
        "b_record_cache": build_record_cache(b_ws, b_row_indices, b_record_col),
        "a_value_cache": build_common_value_cache(a_ws, a_row_indices, a_common_cols),
        "b_value_cache": build_common_value_cache(b_ws, b_row_indices, b_common_cols),
    }


def fill_detail_sheet_for_pair(
    relation_type,
    detail_ws,
    runtime_cache,
):
    """
    按 A vs B 的一类关系写入明细 Sheet。
    以 A 文件为基准：A 行先输出，再输出同 key 对应的 B 行。
    A/2025 行上色，B/2024 行不上色；不同 key 之间不插空行。
    """
    match_type = runtime_cache["match_type"]
    a_rows_by_key = runtime_cache["a_rows_by_key"]
    b_rows_by_key = runtime_cache["b_rows_by_key"]
    ordered_keys = runtime_cache["ordered_keys"]
    a_record_cache = runtime_cache["a_record_cache"]
    b_record_cache = runtime_cache["b_record_cache"]
    a_value_cache = runtime_cache["a_value_cache"]
    b_value_cache = runtime_cache["b_value_cache"]
    a_counts = runtime_cache["a_counts"]
    b_counts = runtime_cache["b_counts"]

    written = 0

    for key in ordered_keys:
        a_count = a_counts.get(key, 0)
        b_count = b_counts.get(key, 0)

        if b_count <= 0:
            continue

        # indirect_key 二次匹配出来的 1 对 1，不放在普通 matched 里；
        # 按需求统一放入“一对多-最近一年”明细 Sheet。
        if match_type == MATCH_TYPE_INDIRECT and a_count == 1 and b_count == 1:
            cur_relation = INDIRECT_MATCHED_DETAIL_RELATION
        else:
            cur_relation = classify_relation_by_counts(a_count, b_count)

        if cur_relation != relation_type:
            continue

        # A/2025 行：上色
        for a_row_idx in a_rows_by_key.get(key, []):
            append_detail_row_fast(
                detail_ws=detail_ws,
                match_type=match_type,
                key=key,
                record_value=a_record_cache.get(a_row_idx),
                cached_common_values=a_value_cache.get(a_row_idx, []),
                row_fill=_A_DETAIL_ROW_FILL,
            )
            written += 1

        # B/2024 行：不上色
        for b_row_idx in b_rows_by_key.get(key, []):
            append_detail_row_fast(
                detail_ws=detail_ws,
                match_type=match_type,
                key=key,
                record_value=b_record_cache.get(b_row_idx),
                cached_common_values=b_value_cache.get(b_row_idx, []),
                row_fill=None,
            )
            written += 1

    return written


def autosize_detail_sheets(sheet_map):
    """简单优化关系明细 Sheet 的列宽。"""
    for ws in sheet_map.values():
        for col_idx in range(1, ws.max_column + 1):
            col_letter = get_column_letter(col_idx)
            header = normalize_header(ws.cell(row=1, column=col_idx).value)

            if header == DETAIL_COL_MATCH_TYPE:
                ws.column_dimensions[col_letter].width = max(12, len(header) + 8)
            elif header == DETAIL_COL_MATCH_KEY:
                ws.column_dimensions[col_letter].width = 45
            elif header == DETAIL_COL_RECORD:
                ws.column_dimensions[col_letter].width = max(12, len(header) + 4)
            else:
                max_len = len(header)
                for row_idx in range(2, min(ws.max_row, 201) + 1):
                    v = ws.cell(row=row_idx, column=col_idx).value
                    if v is None:
                        continue
                    max_len = max(max_len, len(str(v)))
                ws.column_dimensions[col_letter].width = max(10, min(35, max_len + 2))


def apply_filter_to_detail_sheets(sheet_map):
    """刷新关系明细 Sheet 的筛选范围。"""
    for ws in sheet_map.values():
        if ws.max_row >= 1 and ws.max_column >= 1:
            ws.auto_filter.ref = ws.dimensions
            ws.freeze_panes = "A2"


def add_relation_detail_sheets_to_a(a_data, b_data):
    """
    在 A 输出工作簿中新增 3 个关系明细 Sheet：
    - 一对多-最近一年
    - 多对一-最近一年
    - 多对多-最近一年

    原 3 个 Sheet 同时承载 direct_key 和 indirect_key 关系，并通过“匹配类型”字段区分。
    """
    a_wb = a_data["wb"]
    a_ws = a_data["ws"]
    b_ws = b_data["ws"]

    common_headers = get_common_headers_for_detail(a_ws, b_ws)
    sheet_map = create_detail_sheets(a_wb, common_headers)

    direct_cache = build_relation_runtime_cache(a_data, b_data, common_headers, MATCH_TYPE_DIRECT)
    indirect_cache = build_relation_runtime_cache(a_data, b_data, common_headers, MATCH_TYPE_INDIRECT)

    relation_to_sheet = {
        "one_to_many": SHEET_ONE_TO_MANY_1Y,
        "many_to_one": SHEET_MANY_TO_ONE_1Y,
        "many_to_many": SHEET_MANY_TO_MANY_1Y,
    }

    stats = {}
    for relation_type, sheet_name in relation_to_sheet.items():
        detail_ws = sheet_map[sheet_name]
        direct_written = fill_detail_sheet_for_pair(
            relation_type=relation_type,
            detail_ws=detail_ws,
            runtime_cache=direct_cache,
        )
        indirect_written = fill_detail_sheet_for_pair(
            relation_type=relation_type,
            detail_ws=detail_ws,
            runtime_cache=indirect_cache,
        )
        stats[sheet_name] = {
            "direct_key": direct_written,
            "indirect_key": indirect_written,
            "total": direct_written + indirect_written,
        }

    apply_filter_to_detail_sheets(sheet_map)

    if ENABLE_DETAIL_SHEET_AUTOSIZE:
        autosize_detail_sheets(sheet_map)

    print("\nA文件新增关系明细 Sheet 完成：")
    for sheet_name in RELATION_DETAIL_SHEETS:
        item = stats.get(sheet_name, {})
        print(
            f"  {sheet_name}: 写入 {item.get('total', 0)} 行 "
            f"(direct_key={item.get('direct_key', 0)}, indirect_key={item.get('indirect_key', 0)})"
        )

    return stats



# --------------------- 输出和统计 ---------------------

def to_ascii_filename_part(value, fallback="file"):
    """
    将任意文本转成安全的英文文件名片段。

    处理规则：
    1. 先把中文省份名替换成拼音；
    2. 其他中文、空格、特殊符号统一替换成下划线；
    3. 只保留 a-z、0-9、点、横杠、下划线；
    4. 结果为空时使用 fallback。
    """
    text = "" if value is None else str(value).strip()

    if text == "单文件":
        text = "single_file"

    # 长省份优先替换，避免“黑龙江”等被局部误处理。
    for cn_name, py_name in sorted(PROVINCE_TO_PINYIN.items(), key=lambda item: -len(item[0])):
        text = text.replace(cn_name, f"_{py_name}_")

    text = text.lower()
    text = re.sub(r"[^a-z0-9._-]+", "_", text)
    text = re.sub(r"_+", "_", text).strip("._-")

    return text or fallback


def province_to_output_code(province):
    """省份用于输出文件名时，一律转成拼音；未知省份也强制 ASCII 化。"""
    province = "" if province is None else str(province).strip()
    if not province:
        return "unknown"
    if province == "单文件":
        return "single_file"
    return PROVINCE_TO_PINYIN.get(province, to_ascii_filename_part(province, "unknown"))


def make_output_path(input_path, output_dir, province, tag):
    """
    生成输出路径。

    注意：最终输出文件名不包含中文汉字。
    示例：
    - 江西.xlsx -> jiangxi_result_a.xlsx
    - 25江西数据.xlsx -> jiangxi_25_jiangxi_result_a.xlsx
    """
    ensure_dir(output_dir)

    base, ext = os.path.splitext(os.path.basename(input_path))
    province_code = province_to_output_code(province)
    base_part = to_ascii_filename_part(base, "input")
    suffix_part = to_ascii_filename_part(OUTPUT_SUFFIX, "result")
    tag_part = to_ascii_filename_part(tag, "output")

    parts = []
    if province_code and province_code != "single_file" and not base_part.startswith(province_code):
        parts.append(province_code)
    parts.append(base_part)
    if suffix_part:
        parts.append(suffix_part)
    parts.append(tag_part)

    filename = "_".join(part for part in parts if part) + ext.lower()
    return os.path.join(output_dir, filename)


def print_record_stats(label, stats):
    """打印 record 统计信息。"""
    total = sum(stats.values())
    matched = stats.get("matched", 0)
    unique = stats.get("unique", 0)
    duplicate_related = total - matched - unique

    print(f"\n{label} record统计：")
    print(f"  总行数：{total}")
    print(f"  matched：{matched}")
    print(f"  unique：{unique}")
    print(f"  重复/多对多相关：{duplicate_related}")

    xy_items = [(k, v) for k, v in stats.items() if k not in {"matched", "unique"}]
    xy_items.sort(key=lambda x: (-x[1], x[0]))

    if xy_items:
        print("  x-y明细 Top20：")
        for k, v in xy_items[:20]:
            print(f"    {k}: {v}")


def print_right_rate_stats(label, stats):
    """打印 Right_rate 统计。"""
    total = sum(stats.values())
    right = stats.get(1, 0)
    wrong = stats.get(0, 0)
    rate = right / total if total else 0

    print(f"\n{label} 正确率字段统计：")
    print(f"  总行数：{total}")
    print(f"  1：{right}")
    print(f"  0：{wrong}")
    print(f"  1占比：{rate:.2%}")


def save_report(report_rows):
    """保存目录匹配与处理报告。"""
    ensure_dir(REPORT_OUTPUT_DIR)

    report_path = os.path.join(REPORT_OUTPUT_DIR, "match_process_report.xlsx")

    wb = Workbook()
    ws = wb.active
    ws.title = "report"

    headers = [
        "省份",
        "状态",
        "A文件",
        "B文件",
        "A输出",
        "B输出",
        "原因",
        "A_matched",
        "A_unique",
        "A_duplicate_related",
        "B_matched",
        "B_unique",
        "B_duplicate_related",
        "Right_rate_24_1",
        "Right_rate_24_0",
        "A_direct_matched_B编号回填行数",
        "A_indirect_1-1_B编号回填行数",
        "A_matched及1-1_B编号回填行数",
        "A_record非unique_B编号回填行数",
        "A_record非unique_B编号多编号行数",
        "A_record非unique_B编号无可回填行数",
        "A_direct_matched_B历史字段回填行数",
        "A_indirect_1-1_B历史字段回填行数",
        "A_matched及1-1_B历史字段回填行数",
        "A_matched及1-1_B历史字段写入单元格数",
        "耗时秒",
    ]
    ws.append(headers)
    ws.freeze_panes = "A2"

    for row in report_rows:
        ws.append([row.get(h, "") for h in headers])

    for col_idx, header in enumerate(headers, start=1):
        col_letter = get_column_letter(col_idx)
        if header in {"A文件", "B文件", "A输出", "B输出", "原因"}:
            ws.column_dimensions[col_letter].width = 55
        else:
            ws.column_dimensions[col_letter].width = max(12, len(header) + 2)

    wb.save(report_path)
    print(f"\n[报告] 已保存：{report_path}")
    return report_path


def stats_get_duplicate_related(stats):
    total = sum(stats.values())
    return total - stats.get("matched", 0) - stats.get("unique", 0)


# --------------------- 单省份 A/B 对照与目录批处理 ---------------------

def run_compare_ab_pair(a_file, b_file, province):
    """处理单个省份的一组 A/B 文件。"""
    start = time.time()

    print("\n" + "=" * 100)
    print(f"开始处理省份：{province}")
    print(f"A文件：{a_file}")
    print(f"B文件：{b_file}")

    a_data = load_and_scan(a_file, f"A文件（{province}）", "A")
    b_data = load_and_scan(b_file, f"B文件（{province}）", "B")

    # 匹配年份严格来自 B 工作簿中的年份字段，而非目录名/写死的2024。
    b_year_col = find_col_by_aliases(b_data['header_map'], ['年份', 'year', 'Year'], 'B文件年份')
    b_years = set()
    for (ridx, _key) in b_data['rows']:
        raw_year = normalize_value(b_data['ws'].cell(row=ridx, column=b_year_col).value)
        if raw_year:
            year_match = re.search(r'(?<!\d)(?:19|20)\d{2}(?!\d)', raw_year)
            b_years.add(year_match.group(0) if year_match else raw_year)
        if len(b_years) > 1:
            raise ValueError(f'B文件混合多个年份：{sorted(b_years)}；每次只能对应一个历史年份')
    if not b_years:
        raise ValueError('B文件年份字段全空，无法生成匹配年份')
    history_year = next(iter(b_years))

    print("\n开始写入 A 文件输出字段...")
    a_2024_stats, right_24_stats = write_a_outputs(a_data, b_data)

    print("\n开始写入 B 文件输出字段...")
    b_stats = write_b_key_and_record(b_data, a_data)

    print("\n开始对原 unique 数据进行 indirect_key 二次匹配...")
    apply_indirect_unique_matching(a_data, b_data)

    print("\n开始为 A 文件 record-2024 非 unique 行回填 B 编号到 编号-B...")
    fill_a_non_unique_record_b_ids(a_data, b_data)

    # 缓存 B 年份并填入 A 所有主表行（包括三次均未匹配者）。
    a_year_col = find_col_by_aliases(a_data['header_map'], [MATCH_YEAR_COL], MATCH_YEAR_COL)
    a_ws = a_data['ws']
    for row_idx, _key in a_data['rows']:
        a_ws.cell(row=row_idx, column=a_year_col, value=history_year)

    # 二次匹配会把部分 unique 更新成 matched 或 x-y，这里刷新最终统计，确保报告口径等于输出文件口径。
    a_2024_stats = collect_column_stats(a_data, RECORD_2024_COL)
    b_stats = collect_column_stats(b_data, RECORD_COL)
    right_24_stats = collect_column_stats(a_data, OUT_24_RIGHT_COL)

    if ENABLE_RELATION_DETAIL_SHEETS:
        print("\n开始在 A 文件新增 3 个关系明细 Sheet...")
        add_relation_detail_sheets_to_a(a_data, b_data)

    a_output = make_output_path(a_file, OUTPUT_A_DIR, province, "A")
    b_output = make_output_path(b_file, OUTPUT_B_DIR, province, "B") if ENABLE_SAVE_B_OUTPUT else ""

    print("\n开始保存文件...")
    a_data["wb"].save(a_output)
    if ENABLE_SAVE_B_OUTPUT:
        b_data["wb"].save(b_output)
    else:
        print("[INFO] 已关闭 B 文件输出：只保存 A 文件，B 文件仅参与匹配和统计。")

    # 关闭工作簿，释放文件句柄
    try:
        a_data["wb"].close()
        b_data["wb"].close()
    except Exception:
        pass

    print_record_stats(f"{province} A文件 record-2024（A vs B）", a_2024_stats)
    print_record_stats(f"{province} B文件 record（B vs A）", b_stats)
    print_right_rate_stats(f"{province} A文件 Right_rate_24", right_24_stats)

    matched_b_copy_stats = a_data.get("matched_b_copy_stats", {})

    elapsed = time.time() - start

    print(f"\n省份 {province} 处理完成")
    print(f"A文件输出：{a_output}")
    if ENABLE_SAVE_B_OUTPUT:
        print(f"B文件输出：{b_output}")
    else:
        print("B文件输出：已关闭，不保存 B 结果文件")
    print(f"耗时：{elapsed:.2f} 秒")

    return {
        "省份": province,
        "状态": "成功",
        "A文件": a_file,
        "B文件": b_file,
        "A输出": a_output,
        "B输出": b_output,
        "原因": "",
        "A_matched": a_2024_stats.get("matched", 0),
        "A_unique": a_2024_stats.get("unique", 0),
        "A_duplicate_related": stats_get_duplicate_related(a_2024_stats),
        "B_matched": b_stats.get("matched", 0),
        "B_unique": b_stats.get("unique", 0),
        "B_duplicate_related": stats_get_duplicate_related(b_stats),
        "Right_rate_24_1": right_24_stats.get(1, 0),
        "Right_rate_24_0": right_24_stats.get(0, 0),
        "A_direct_matched_B编号回填行数": matched_b_copy_stats.get("direct_id_copy_count", 0),
        "A_indirect_1-1_B编号回填行数": matched_b_copy_stats.get("indirect_id_copy_count", 0),
        "A_matched及1-1_B编号回填行数": matched_b_copy_stats.get("id_copy_count", 0),
        "A_record非unique_B编号回填行数": matched_b_copy_stats.get("non_unique_id_copy_count", 0),
        "A_record非unique_B编号多编号行数": matched_b_copy_stats.get("non_unique_multi_id_count", 0),
        "A_record非unique_B编号无可回填行数": matched_b_copy_stats.get("non_unique_id_empty_count", 0),
        "A_direct_matched_B历史字段回填行数": matched_b_copy_stats.get("direct_extra_row_count", 0),
        "A_indirect_1-1_B历史字段回填行数": matched_b_copy_stats.get("indirect_extra_row_count", 0),
        "A_matched及1-1_B历史字段回填行数": matched_b_copy_stats.get("extra_row_count", 0),
        "A_matched及1-1_B历史字段写入单元格数": matched_b_copy_stats.get("extra_cell_count", 0),
        "耗时秒": round(elapsed, 2),
    }



def _collect_worker_runtime_config():
    """
    收集父进程当前配置，用于 macOS/Windows 多进程子进程。

    说明：
    ProcessPoolExecutor 在 macOS/Windows 上通常会重新导入本模块，
    如果 run_all_pipeline.py 运行时动态改了 OUTPUT_A_DIR / ENABLE_SAVE_B_OUTPUT 等全局配置，
    子进程不一定能继承。这里显式把当前配置传给子进程，避免并行时输出到旧目录。
    """
    config = {}
    for name, value in globals().items():
        if not name.isupper():
            continue
        if name.startswith("_"):
            continue
        if callable(value):
            continue
        config[name] = value
    return config


def _apply_worker_runtime_config(config):
    """在子进程中应用父进程传入的配置。"""
    if config:
        globals().update(config)


def run_compare_ab_pair_with_config(a_file, b_file, province, runtime_config):
    """多进程 worker 包装函数：先应用父进程配置，再处理单个省份。"""
    _apply_worker_runtime_config(runtime_config)
    return run_compare_ab_pair(a_file, b_file, province)

def run_compare_ab_dirs():
    """主函数：A目录 vs B目录 批量按省份配对处理。"""
    total_start = time.time()

    ensure_dir(OUTPUT_A_DIR)
    if ENABLE_SAVE_B_OUTPUT:
        ensure_dir(OUTPUT_B_DIR)
    if ENABLE_SAVE_REPORT:
        ensure_dir(REPORT_OUTPUT_DIR)

    pairs, problems = build_ab_pairs(A_DIR, B_DIR)
    if not pairs:
        details = "；".join(
            f"{item.get('状态')}: {item.get('原因')}"
            for item in problems[:8]
        )
        raise ValueError(
            "A/B 输入没有可匹配的同省份唯一 Excel 文件。"
            f" A={A_DIR}，B={B_DIR}。"
            f" {details or '请检查两侧文件名或上级目录的省份名称。'}"
        )

    print("=" * 100)
    print("目录配对完成")
    print(f"A目录：{A_DIR}")
    print(f"B目录：{B_DIR}")
    print(f"成功配对省份数量：{len(pairs)}")
    print(f"问题数量：{len(problems)}")
    print(f"并行省份数 MAX_WORKERS：{MAX_WORKERS}")

    if pairs and PRINT_PAIR_LIST:
        print("\n配对列表：")
        for item in pairs:
            print(f"  {item['province']}：")
            print(f"    A = {item['a_file']}")
            print(f"    B = {item['b_file']}")

    if problems:
        print("\n目录配对问题：")
        for p in problems:
            print(f"  [{p.get('状态')}] {p.get('省份')} | {p.get('原因')}")

    report_rows = []
    report_rows.extend(problems)

    success_count = 0
    fail_count = 0

    # MAX_WORKERS=1 时走串行，便于低内存环境稳定运行；>1 时按省份并行。
    if MAX_WORKERS <= 1 or len(pairs) <= 1:
        for item in pairs:
            province = item["province"]
            a_file = item["a_file"]
            b_file = item["b_file"]

            try:
                result = run_compare_ab_pair(a_file, b_file, province)
                report_rows.append(result)
                success_count += 1

            except Exception as e:
                fail_count += 1
                error_msg = str(e)
                print("\n" + "!" * 100)
                print(f"[失败] 省份：{province}")
                print(f"A文件：{a_file}")
                print(f"B文件：{b_file}")
                print(f"错误：{error_msg}")
                print("!" * 100)

                report_rows.append({
                    "省份": province,
                    "状态": "处理失败",
                    "A文件": a_file,
                    "B文件": b_file,
                    "A输出": "",
                    "B输出": "",
                    "原因": error_msg,
                })
    else:
        # macOS / Windows 多进程会重新导入模块，动态修改的输出目录不会天然进入子进程。
        # 所以这里把父进程当前配置显式传给每个 worker，MAX_WORKERS=2 也能输出到临时目录。
        runtime_config = _collect_worker_runtime_config()

        with ProcessPoolExecutor(max_workers=MAX_WORKERS) as executor:
            future_to_item = {
                executor.submit(
                    run_compare_ab_pair_with_config,
                    item["a_file"],
                    item["b_file"],
                    item["province"],
                    runtime_config,
                ): item
                for item in pairs
            }

            for future in as_completed(future_to_item):
                item = future_to_item[future]
                province = item["province"]
                a_file = item["a_file"]
                b_file = item["b_file"]

                try:
                    result = future.result()
                    report_rows.append(result)
                    success_count += 1

                except Exception as e:
                    fail_count += 1
                    error_msg = str(e)
                    print("\n" + "!" * 100)
                    print(f"[失败] 省份：{province}")
                    print(f"A文件：{a_file}")
                    print(f"B文件：{b_file}")
                    print(f"错误：{error_msg}")
                    print("!" * 100)

                    report_rows.append({
                        "省份": province,
                        "状态": "处理失败",
                        "A文件": a_file,
                        "B文件": b_file,
                        "A输出": "",
                        "B输出": "",
                        "原因": error_msg,
                    })

    # 报告按省份配置顺序排序，避免并行完成顺序导致报告顺序乱。
    province_order = {p: i for i, p in enumerate(PROVINCE_NAMES)}
    report_rows.sort(key=lambda r: (province_order.get(r.get("省份", ""), 999), r.get("状态", "")))

    if ENABLE_SAVE_REPORT:
        report_path = save_report(report_rows)
    else:
        report_path = ""
        print("\n[报告] 已关闭，不生成 match_process_report.xlsx")

    elapsed = time.time() - total_start

    print("\n" + "=" * 100)
    print("全部处理完成")
    print(f"成功：{success_count}")
    print(f"失败：{fail_count}")
    print(f"目录配对问题：{len(problems)}")
    print(f"A输出目录：{OUTPUT_A_DIR}")
    if ENABLE_SAVE_B_OUTPUT:
        print(f"B输出目录：{OUTPUT_B_DIR}")
    else:
        print("B输出目录：已关闭，不生成 B 输出文件")
    if ENABLE_SAVE_REPORT:
        print(f"报告文件：{report_path}")
    else:
        print("报告文件：已关闭")
    print(f"总耗时：{elapsed:.2f} 秒")

    return {
        "success_count": success_count,
        "fail_count": fail_count,
        "problem_count": len(problems),
        "report_path": report_path,
        "output_a_dir": OUTPUT_A_DIR,
        "output_b_dir": OUTPUT_B_DIR if ENABLE_SAVE_B_OUTPUT else "",
    }


# ===================== 命令行入口 =====================
# 在 Jupyter 中仍然可以修改配置区后手动执行：run_compare_ab_dirs()
# 在命令行中推荐使用：python ab_compare_first_script.py --a-dir "..." --b-dir "..." --output-a-dir "..."

def str_to_bool(value) -> bool:
    """命令行布尔参数兼容：true/false/1/0/yes/no。"""
    if isinstance(value, bool):
        return value
    text = str(value).strip().lower()
    if text in {"1", "true", "t", "yes", "y", "是", "开启", "开"}:
        return True
    if text in {"0", "false", "f", "no", "n", "否", "关闭", "关"}:
        return False
    raise argparse.ArgumentTypeError(f"无法识别布尔值：{value}")


def build_arg_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="A/B 历年招生计划目录批量对照脚本。",
        formatter_class=argparse.ArgumentDefaultsHelpFormatter,
    )
    parser.add_argument("--a-dir", default=A_DIR, help="A目录，当前年数据目录。")
    parser.add_argument("--b-dir", default=B_DIR, help="B目录，历史年数据目录。")
    parser.add_argument("--output-a-dir", default=OUTPUT_A_DIR, help="A结果输出目录。")
    parser.add_argument("--output-b-dir", default=OUTPUT_B_DIR, help="B结果输出目录；只有 --save-b-output true 时使用。")
    parser.add_argument("--save-b-output", type=str_to_bool, default=ENABLE_SAVE_B_OUTPUT, help="是否保存 B 输出文件。")
    parser.add_argument("--save-report", type=str_to_bool, default=ENABLE_SAVE_REPORT, help="是否生成目录匹配报告。")
    parser.add_argument("--report-output-dir", default=REPORT_OUTPUT_DIR, help="目录匹配报告输出目录。")
    parser.add_argument("--sheet-name", default=SHEET_NAME, help="指定读取的工作表名；不传则使用活动工作表。")
    parser.add_argument("--output-suffix", default=OUTPUT_SUFFIX, help="输出文件后缀。")
    parser.add_argument("--max-workers", type=int, default=MAX_WORKERS, help="并行处理省份数量；内存压力大时设为 1。")
    parser.add_argument("--print-pair-list", type=str_to_bool, default=PRINT_PAIR_LIST, help="是否打印配对文件列表。")
    parser.add_argument("--relation-detail-sheets", type=str_to_bool, default=ENABLE_RELATION_DETAIL_SHEETS, help="是否生成一对多/多对一/多对多关系明细 Sheet。")
    parser.add_argument("--delete-old-output-cols", type=str_to_bool, default=DELETE_OLD_OUTPUT_COLS, help="运行前是否删除旧输出列，避免重复字段干扰。")
    return parser


def cli(argv=None):
    args = build_arg_parser().parse_args(argv)

    global A_DIR, B_DIR, OUTPUT_A_DIR, OUTPUT_B_DIR
    global ENABLE_SAVE_B_OUTPUT, ENABLE_SAVE_REPORT, REPORT_OUTPUT_DIR
    global SHEET_NAME, OUTPUT_SUFFIX, MAX_WORKERS, PRINT_PAIR_LIST
    global ENABLE_RELATION_DETAIL_SHEETS, DELETE_OLD_OUTPUT_COLS

    A_DIR = args.a_dir
    B_DIR = args.b_dir
    OUTPUT_A_DIR = args.output_a_dir
    OUTPUT_B_DIR = args.output_b_dir
    ENABLE_SAVE_B_OUTPUT = args.save_b_output
    ENABLE_SAVE_REPORT = args.save_report
    REPORT_OUTPUT_DIR = args.report_output_dir
    SHEET_NAME = args.sheet_name if args.sheet_name not in {"", "None", "none", None} else None
    OUTPUT_SUFFIX = args.output_suffix
    MAX_WORKERS = args.max_workers
    PRINT_PAIR_LIST = args.print_pair_list
    ENABLE_RELATION_DETAIL_SHEETS = args.relation_detail_sheets
    DELETE_OLD_OUTPUT_COLS = args.delete_old_output_cols

    return run_compare_ab_dirs()


if __name__ == "__main__":
    cli()
