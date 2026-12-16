# -*- coding: utf-8 -*-
"""
关系明细 Sheet direct_key + match_word 二次精确匹配后处理项目

用途：
1. 先运行“历年招生计划 A/B 目录批量对照脚本”，生成 A 输出文件。
2. 本脚本读取 A 输出文件中的三个关系明细 Sheet：
   - 一对多-最近一年
   - 多对一-最近一年
   - 多对多-最近一年
3. 只处理“匹配类型”字段为 direct_key 的数据。
4. 按该行“专业备注”提取 match_word；如果“专业标签”包含“公费师范”或“优师”，追加“师范类”。
5. 先把 match_word 忽略所有标点符号和空白，再按“每个文字/数字”转成无序字符集合；
   再使用“历年匹配key + match_word字符集合key”作为新的 direct 精确匹配 key，
   按不同年份之间的数据重新计算 record_direct。
6. 对 record_direct = matched 且属于 A/当前年份的数据，回填对应 B/历史年份行的“编号”到 eid_direct。

说明：
- 不使用 pandas，只使用 openpyxl。
- match_word 提取逻辑来自 match_word_extractor.py。
- 本脚本不会重新跑 A/B 主表对照，只后处理已经生成的 A 输出结果文件。
"""

from __future__ import annotations

import argparse
import os
import re
import shutil
import unicodedata
from collections import Counter, defaultdict
from pathlib import Path
from copy import copy

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

try:
    from match_word_extractor import process_text as extract_match_word
except Exception as exc:
    raise RuntimeError(
        "无法导入 match_word_extractor.py。请确认本脚本和 match_word_extractor.py 在同一个目录下。"
    ) from exc


# =========================
# 配置区：只需要改这里
# =========================

# 文件输入输出路径已移动到 main() 里配置。
# 这里保留的都是非路径类配置。

# 输出文件后缀
OUTPUT_SUFFIX = "-direct-match"

# 如果 True：输出文件会保留输入文件的所有内容，只新增/覆盖 match_word、record_direct、eid_direct 三列
# 如果 False：不复制样式/内容副本，直接读取后另存；一般保持 True 即可
SAVE_AS_NEW_FILE = True

# 需要处理的三个关系明细 Sheet
RELATION_DETAIL_SHEETS = [
    "一对多-最近一年",
    "多对一-最近一年",
    "多对多-最近一年",
]

# 字段名配置
MATCH_TYPE_COL = "匹配类型"
MATCH_TYPE_DIRECT_VALUE = "direct_key"
MATCH_KEY_COL = "历年匹配key"
REMARK_COL_ALIASES = ["专业备注"]
MAJOR_LABEL_COL_ALIASES = ["专业标签"]
YEAR_COL_ALIASES = ["年份", "year", "Year"]
ID_COL_ALIASES = ["编号"]

# 新增输出字段
MATCH_WORD_COL = "match_word"
RECORD_DIRECT_COL = "record_direct"
RULE1_ONE_TO_ONE_RECORD = "rule1:1-1"  # 内部标记：规则 1 产出的 1-1（展示为 1-1 / 60%）
EID_DIRECT_COL = "eid_direct"  # 内部处理用，最终列不保留
THIRD_KEY_COL = "第三次匹配key"
THIRD_TYPE_COL = "第三次匹配类型"
THIRD_RESULT_COL = "第三次匹配结果"
THIRD_SIM_COL = "相似度"
FIRST_TYPE_COL = "第一匹配类型"
FIRST_RESULT_COL = "第一次匹配结果"
SECOND_KEY_COL = "第二次匹配key"
SECOND_TYPE_COL = "第二次匹配类型"
SECOND_RESULT_COL = "第二次匹配结果"
MATCH_YEAR_COL = "匹配年份"
LEGACY_COLS = ["record-2024", "record_direct", "编号-b", "indirect_key", "eid_direct"]

# 新 direct key 拼接符：历年匹配key + match_word集合key
DIRECT_KEY_JOINER = "||"

# 旧版按词拆分的配置仍保留，但 v7 字符集合匹配逻辑不再依赖它们。
MATCH_WORD_ITEM_SPLIT_RE = re.compile(r"[;；,，、]+")
MATCH_WORD_SET_JOINER = ";"
TEACHER_TRAINING_LABEL_KEYWORDS = ("公费师范", "优师")
TEACHER_TRAINING_MATCH_WORD = "师范类"

# 是否每次运行前清空旧输出列内容
CLEAR_OLD_OUTPUT_VALUES = True

# 当前年识别：
# - 留空 ""：自动取当前 Sheet direct_key 数据中“年份”的最大数值作为 A/当前年，例如 2025；
# - 如果你的年份不是数字，或者需要强制指定，可以写成 "2025"。
CURRENT_YEAR_VALUE = ""

# 历史年识别：
# - 留空 ""：自动把非当前年的年份都视为 B/历史年；
# - 如果只想指定某一年作为 B，例如 "2024"，可以填写。
HISTORY_YEAR_VALUE = ""

# 支持的 Excel 文件后缀
SUPPORTED_EXTENSIONS = {".xlsx", ".xlsm"}

# 是否打印每个文件/Sheet的处理统计
PRINT_DETAIL_LOG = True


# =========================
# 基础工具
# =========================

_SPACE_RE = re.compile(r"\s+")
_NUM_YEAR_RE = re.compile(r"\d{4}")


def normalize_header(value) -> str:
    if value is None:
        return ""
    return str(value).strip().replace("\u3000", " ")


def normalize_value(value) -> str:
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
    return _SPACE_RE.sub(" ", str(value).strip().replace("\u3000", " "))


def normalize_key_part(value) -> str:
    """direct 新 key 字段标准化。"""
    return re.sub(r"\s+", "", normalize_value(value))


def major_label_needs_teacher_training_match_word(value) -> bool:
    """专业标签包含公费师范/优师时，match_word 需要补充“师范类”。"""
    text = normalize_value(value)
    return bool(text and any(keyword in text for keyword in TEACHER_TRAINING_LABEL_KEYWORDS))


def append_match_word_item(match_word, item) -> str:
    """追加一个 match_word 词条，并避免重复。"""
    base = normalize_value(match_word)
    item = normalize_value(item)
    if not item:
        return base

    parts = [normalize_value(part) for part in MATCH_WORD_ITEM_SPLIT_RE.split(base) if normalize_value(part)]
    if item in parts:
        return base
    if not base:
        return item
    return f"{base}{MATCH_WORD_SET_JOINER}{item}"


def enrich_match_word_by_major_label(match_word, major_label) -> str:
    """根据专业标签补充 match_word。"""
    if major_label_needs_teacher_training_match_word(major_label):
        return append_match_word_item(match_word, TEACHER_TRAINING_MATCH_WORD)
    return normalize_value(match_word)


def remove_punctuation_and_space(value) -> str:
    """
    删除字符串里的所有 Unicode 标点符号和空白。

    说明：
    - 中文/英文逗号、分号、括号、引号、顿号等都会删除；
    - 数字、英文字母、中文、数学符号 + 会保留，避免 5+3 被误改成 53。
    """
    text = normalize_value(value)
    if not text:
        return ""
    chars = []
    for ch in text:
        if ch.isspace():
            continue
        if unicodedata.category(ch).startswith("P"):
            continue
        chars.append(ch)
    return "".join(chars)


def longest_common_prefix(items) -> str:
    """返回多个字符串的最长公共前缀。"""
    items = [str(x) for x in items if x]
    if len(items) < 2:
        return ""

    prefix = items[0]
    for item in items[1:]:
        while prefix and not item.startswith(prefix):
            prefix = prefix[:-1]
        if not prefix:
            return ""
    return prefix


def compact_tokens_to_single_key(tokens) -> str:
    """
    把多个 match_word 词压成一个内部匹配 key。

    规则：
    1. 集合不要求顺序：先去重并排序；
    2. 默认直接拼接成一个整体字符串；
    3. 如果所有 token 存在长度 >= 2 的公共中文前缀，则只保留一次公共前缀，
       后续 token 去掉公共前缀后再拼接。

    例：
    - 材料化学;材料物理 -> 材料化学物理
    - 材料物理;材料化学 -> 材料化学物理
    - 元培;数学类       -> 元培数学类
    """
    uniq = sorted(set([t for t in tokens if t]))
    if not uniq:
        return ""
    if len(uniq) == 1:
        return uniq[0]

    prefix = longest_common_prefix(uniq)

    # 只压缩长度 >= 2 的公共中文前缀，避免“会计;会展”这种只因第一个字相同而误压缩。
    if len(prefix) >= 2 and re.fullmatch(r"[\u4e00-\u9fa5]+", prefix):
        tails = [x[len(prefix):] for x in uniq]
        # 所有词去掉前缀后仍有内容，才压缩；否则直接拼接更安全。
        if all(tails):
            return prefix + "".join(tails)

    return "".join(uniq)


def normalize_match_word_to_set_key(match_word) -> str:
    """
    把提取出来的 match_word 转成用于匹配的“字符集合 key”。

    处理逻辑：
    1. 不再按词之间的关系处理，也不再保留词顺序；
    2. 直接遍历整个 match_word 字符串；
    3. 只保留 Unicode 字母或数字：中文、英文、数字都会保留；
    4. 忽略所有标点符号、空白、连接符号等；
    5. 每个字/数字只保留一次，转成无序集合；
    6. 为了让程序内部 key 稳定，把集合排序后拼成字符串。

    例如：
    - 材料化学;材料物理 -> 字符集合 {材, 料, 化, 学, 物, 理}
    - 材料物理;材料化学 -> 字符集合 {材, 料, 化, 学, 物, 理}
    - 基础拔尖;基础拔尖班;优培计划;化学和化学
      -> 字符集合 {基, 础, 拔, 尖, 班, 优, 培, 计, 划, 化, 学, 和}

    注意：
    - 这里输出的是内部匹配 key，不改变 Excel 里展示的 match_word 原值；
    - 集合本身不要求顺序，排序只是为了保证同一个集合每次生成相同的字符串 key。
    """
    text = normalize_value(match_word)
    if not text:
        return ""

    # NFKC：把全角数字/英文字母统一成半角，避免 ５ 和 5 被当成不同元素。
    text = unicodedata.normalize("NFKC", text)

    chars = set()
    for ch in text:
        if ch.isspace():
            continue
        category = unicodedata.category(ch)
        # L = Letter，包含中文/英文等文字；N = Number，包含数字。
        if category.startswith("L") or category.startswith("N"):
            chars.add(ch)

    if not chars:
        return ""

    return "".join(sorted(chars))

def normalize_year_value(value) -> str:
    """年份标准化。2025.0 -> 2025；含文本时优先抽取4位年份。"""
    text = normalize_value(value)
    if not text:
        return ""
    m = _NUM_YEAR_RE.search(text)
    if m:
        return m.group(0)
    return text


def is_supported_excel_file(path_or_name) -> bool:
    name = Path(path_or_name).name
    if not name:
        return False
    if name.startswith("~$") or name.startswith("."):
        return False
    if name.lower() in {".ds_store", "thumbs.db"}:
        return False
    return Path(name).suffix.lower() in SUPPORTED_EXTENSIONS


def build_header_map(ws) -> dict[str, int]:
    header_map = {}
    for cell in ws[1]:
        name = normalize_header(cell.value)
        if name and name not in header_map:
            header_map[name] = cell.column
    return header_map


def find_col(header_map: dict[str, int], aliases, required=True, desc="字段"):
    for alias in aliases:
        name = normalize_header(alias)
        if name in header_map:
            return header_map[name]
    if required:
        raise ValueError(f"缺少必要{desc}：{aliases}，当前表头：{list(header_map.keys())}")
    return None


def copy_header_style(src_cell, dst_cell):
    if src_cell is None:
        return
    if src_cell.has_style:
        dst_cell.font = copy(src_cell.font)
        dst_cell.fill = copy(src_cell.fill)
        dst_cell.border = copy(src_cell.border)
        dst_cell.alignment = copy(src_cell.alignment)
        dst_cell.number_format = src_cell.number_format
        dst_cell.protection = copy(src_cell.protection)


def ensure_columns(ws, header_names: list[str]) -> dict[str, int]:
    """确保列存在；不存在就追加到最后。"""
    header_map = build_header_map(ws)
    result = {}

    for header in header_names:
        header = normalize_header(header)
        if header in header_map:
            result[header] = header_map[header]
            continue

        new_col = ws.max_column + 1
        ws.cell(row=1, column=new_col, value=header)
        if new_col > 1:
            copy_header_style(ws.cell(row=1, column=new_col - 1), ws.cell(row=1, column=new_col))
            prev_width = ws.column_dimensions[get_column_letter(new_col - 1)].width
            ws.column_dimensions[get_column_letter(new_col)].width = max(prev_width or 12, len(header) + 4)
        header_map[header] = new_col
        result[header] = new_col

    return result


def clear_output_columns(ws, col_indices: list[int]):
    if not col_indices:
        return
    for row_idx in range(2, ws.max_row + 1):
        for col_idx in col_indices:
            ws.cell(row=row_idx, column=col_idx).value = None


def get_input_files(input_path: str) -> list[str]:
    p = Path(input_path)
    if p.is_file():
        if not is_supported_excel_file(p.name):
            raise ValueError(f"不是受支持的 Excel 文件：{input_path}")
        return [str(p)]
    if p.is_dir():
        return sorted(
            str(x) for x in p.iterdir()
            if x.is_file() and is_supported_excel_file(x.name)
        )
    raise ValueError(f"INPUT_PATH 不存在：{input_path}")


def make_output_path(input_file: str, output_dir: str, output_suffix: str = OUTPUT_SUFFIX) -> str:
    out_dir = Path(output_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    src = Path(input_file)
    return str(out_dir / f"{src.stem}{output_suffix}{src.suffix}")


# =========================
# direct_key + match_word 匹配逻辑
# =========================


def compose_direct_match_key(base_key, match_word) -> str:
    """
    组装 direct 二次匹配 key。

    注意：这里不再直接使用原始 match_word 字符串，
    而是使用“忽略标点 + 按文字/数字去重排序后的 match_word 字符集合 key”。
    """
    base = normalize_key_part(base_key)
    mw = normalize_match_word_to_set_key(match_word)
    if not base and not mw:
        return ""
    return DIRECT_KEY_JOINER.join([base, mw])


def detect_current_year(years: list[str]) -> str:
    if CURRENT_YEAR_VALUE:
        return normalize_year_value(CURRENT_YEAR_VALUE)

    numeric_years = []
    for y in years:
        yy = normalize_year_value(y)
        if yy.isdigit():
            numeric_years.append(int(yy))
    if numeric_years:
        return str(max(numeric_years))

    # 兜底：没有数字年份时，使用出现顺序里的第一个年份作为当前年。
    for y in years:
        if normalize_year_value(y):
            return normalize_year_value(y)
    return ""


def is_allowed_counterpart_year(year: str, other_year: str, current_year: str = "") -> bool:
    """
    判断 other_year 是否允许作为 year 的跨年比对目标年份（双向对称过滤）。

    规则：
    1) 同年份不比对；
    2) 未指定 HISTORY_YEAR_VALUE 时，任何非同年份均可比对；
    3) 指定了 HISTORY_YEAR_VALUE 时：
       - 若当前行属于 A/当前年，则只与 HISTORY_YEAR_VALUE（历史年）比对；
       - 若当前行属于 B/历史年（等于 HISTORY_YEAR_VALUE），则只与 current_year（当前年）比对；
       - 若存在既非 current_year 也非 HISTORY_YEAR_VALUE 的其他年份，不参与双方互配。
    """
    y_norm = normalize_year_value(year)
    oy_norm = normalize_year_value(other_year)
    if not y_norm or not oy_norm or oy_norm == y_norm:
        return False

    hist_norm = normalize_year_value(HISTORY_YEAR_VALUE)
    if not hist_norm:
        return True

    cur_norm = normalize_year_value(current_year)
    if cur_norm:
        if y_norm == cur_norm:
            return oy_norm == hist_norm
        if y_norm == hist_norm:
            return oy_norm == cur_norm
        return False

    # 兜底：外部旧调用未传 current_year 时，历史年与非历史年双向对称比对。
    if y_norm == hist_norm:
        return oy_norm != hist_norm
    return oy_norm == hist_norm


def get_record_value_by_year(
    key: str,
    year: str,
    key_year_counter: dict[tuple[str, str], int],
    years_for_key: dict[str, set[str]],
    current_year: str = "",
) -> str:
    """
    只在不同年份之间比较（按 HISTORY_YEAR_VALUE 双向对称过滤）。
    current_n = 当前行所在年份中该 key 的数量；
    other_n   = 允许比对的对侧年份中该 key 的总数量。
    """
    if not key:
        return "unique"

    current_n = key_year_counter.get((key, year), 0)
    other_n = 0
    for other_year in years_for_key.get(key, set()):
        if not is_allowed_counterpart_year(year, other_year, current_year):
            continue
        other_n += key_year_counter.get((key, other_year), 0)

    if other_n == 0:
        return "unique"
    if current_n == 1 and other_n == 1:
        return "matched"
    return f"{current_n}-{other_n}"



def join_distinct_values(values, sep=",") -> str:
    """把编号等字段去空、去重后拼接。"""
    seen = set()
    out = []
    for value in values:
        text = normalize_value(value)
        if not text or text in seen:
            continue
        seen.add(text)
        out.append(text)
    return sep.join(out)


def merge_backfill_value(old_value, new_value, sep=";") -> str:
    """主表回填时，同一个编号如果在多个副表单出现，保留去重后的多个结果。"""
    old_text = normalize_value(old_value)
    new_text = normalize_value(new_value)
    if not old_text:
        return new_text
    if not new_text:
        return old_text

    parts = []
    seen = set()
    for piece in old_text.split(sep) + new_text.split(sep):
        piece = normalize_value(piece)
        if piece and piece not in seen:
            seen.add(piece)
            parts.append(piece)
    return sep.join(parts)


def standardize_third_record(raw):
    """
    第三轮展示标准化：
    - matched    -> ('matched', 0.90)  # 初始 direct_key 精确 1-1
    - 1-1        -> ('matched', 0.60)  # 规则 2（排除法）剩余 1-1
    - rule1:1-1  -> ('1-1', 0.60)      # 规则 1（仅 matched/unique 且单年 unique）1-1
    - 其他 x-y   -> ('1-n', None)
    """
    raw = normalize_value(raw)
    if raw == 'matched':
        return 'matched', 0.90
    if raw == '1-1':
        return 'matched', 0.60
    if raw == RULE1_ONE_TO_ONE_RECORD:
        return '1-1', 0.60
    if re.fullmatch(r'\d+-\d+', raw):
        return '1-n', None
    return raw, None


def merge_main_backfill_map(target: dict[str, dict[str, str]], id_value, match_word, record_direct, eid_direct, third_key='', third_similarity=None):
    """按编号聚合需要回填到主表的 match_word / record_direct / eid_direct。"""
    row_id = normalize_value(id_value)
    if not row_id:
        return

    item = target.setdefault(row_id, {
        MATCH_WORD_COL: "",
        RECORD_DIRECT_COL: "",
        EID_DIRECT_COL: "",
        THIRD_KEY_COL: "",
        THIRD_SIM_COL: None,
    })
    item[MATCH_WORD_COL] = merge_backfill_value(item.get(MATCH_WORD_COL, ""), match_word)
    item[RECORD_DIRECT_COL] = merge_backfill_value(item.get(RECORD_DIRECT_COL, ""), record_direct)
    item[EID_DIRECT_COL] = merge_backfill_value(item.get(EID_DIRECT_COL, ""), eid_direct)
    item[THIRD_KEY_COL] = merge_backfill_value(item.get(THIRD_KEY_COL, ""), third_key)
    if third_similarity is not None:
        current_score = item.get(THIRD_SIM_COL)
        item[THIRD_SIM_COL] = max(current_score or 0, third_similarity)


def is_history_year(year: str, current_year: str) -> bool:
    """判断某个年份是否属于 B/历史年份。"""
    yy = normalize_year_value(year)
    cur = normalize_year_value(current_year)
    if not yy:
        return False
    if yy == cur:
        return False
    if HISTORY_YEAR_VALUE and yy != normalize_year_value(HISTORY_YEAR_VALUE):
        return False
    return True


def collect_other_year_items(rows_by_key_year, years_for_key, key, year, current_year=""):
    """按 key 取当前年份以外、且符合 HISTORY_YEAR_VALUE 双向对称限制的行。"""
    out = []
    for other_year in years_for_key.get(key, set()):
        if not is_allowed_counterpart_year(year, other_year, current_year):
            continue
        out.extend(rows_by_key_year.get((key, other_year), []))
    return out


def apply_direct_record_post_rules(direct_rows, current_year: str):
    """
    对三个副表单中 direct_key 行的 record_direct 进行二次规则修正。

    初始 record_direct：按“历年匹配key + match_word集合key”跨年份匹配。
    新增规则：
    1）如果同一历年匹配key组内，初始结果只有 matched/unique，且 unique 全部集中在某一年，
       则把原 unique 行改成 x-y：x=该年 unique 行数，y=同组另一年总行数（不剔除已匹配行）；
       若 x-y 为 1-1，内部标记为 rule1:1-1（最终第三次匹配类型输出为 1-1、相似度保留 60%），
       否则输出 1-n（相似度留空）；如果 unique 年是 A/当前年，则 eid_direct 填同组 B/历史年编号。
    2）其他情况：忽略初始 matched 行，对剩余非 matched 行按“历年匹配key”重新统计各年份数量，
       不再看 match_word，写成 z-w（若为 1-1 则输出 matched / 60%，否则输出 1-n）；
       A/当前年行的 eid_direct 填对应 B/历史年非 matched 行编号。
    """
    rows_by_base_key = defaultdict(list)
    for item in direct_rows:
        base_key = item.get("base_key", "")
        if base_key:
            rows_by_base_key[base_key].append(item)

    post_changed_rows = 0
    post_eid_filled_rows = 0

    for base_key, group_rows in rows_by_base_key.items():
        records = {normalize_value(item.get("record_direct")) for item in group_rows if normalize_value(item.get("record_direct"))}
        if not records:
            continue

        matched_rows = [item for item in group_rows if normalize_value(item.get("record_direct")) == "matched"]
        nonmatched_rows = [item for item in group_rows if normalize_value(item.get("record_direct")) != "matched"]
        unique_rows = [item for item in group_rows if normalize_value(item.get("record_direct")) == "unique"]

        if not nonmatched_rows:
            continue

        # 该组按原始历年匹配key统计所有年份总量，用于规则 1 的 y。
        all_rows_by_year = defaultdict(list)
        for item in group_rows:
            y = normalize_year_value(item.get("year"))
            if y:
                all_rows_by_year[y].append(item)

        # 规则 1：组内除了 matched 就是 unique，且 unique 全集中在某一年。
        unique_years = {normalize_year_value(item.get("year")) for item in unique_rows if normalize_year_value(item.get("year"))}
        if records.issubset({"matched", "unique"}) and unique_rows and len(unique_years) == 1:
            unique_year = next(iter(unique_years))
            other_rows_all = []
            for other_year, items in all_rows_by_year.items():
                if not is_allowed_counterpart_year(unique_year, other_year, current_year):
                    continue
                other_rows_all.extend(items)

            x = len(unique_rows)
            y = len(other_rows_all)
            new_record = RULE1_ONE_TO_ONE_RECORD if (x == 1 and y == 1) else f"{x}-{y}"
            other_ids = join_distinct_values([item.get("id_value") for item in other_rows_all])

            for item in unique_rows:
                if normalize_value(item.get("record_direct")) != new_record:
                    post_changed_rows += 1
                item["record_direct"] = new_record

                if normalize_year_value(unique_year) == normalize_year_value(current_year) and other_ids:
                    item["eid_direct"] = other_ids
                    post_eid_filled_rows += 1
            continue

        # 规则 2：其他情况，忽略 matched 行，只用“历年匹配key”重算非 matched 数据。
        nonmatched_by_year = defaultdict(list)
        for item in nonmatched_rows:
            y = normalize_year_value(item.get("year"))
            if y:
                nonmatched_by_year[y].append(item)

        for item in nonmatched_rows:
            year = normalize_year_value(item.get("year"))
            if not year:
                item["record_direct"] = "unique"
                continue

            current_n = len(nonmatched_by_year.get(year, []))
            other_rows = []
            for other_year, items in nonmatched_by_year.items():
                if not is_allowed_counterpart_year(year, other_year, current_year):
                    continue
                other_rows.extend(items)
            other_n = len(other_rows)
            new_record = f"{current_n}-{other_n}"
            if normalize_value(item.get("record_direct")) != new_record:
                post_changed_rows += 1
            item["record_direct"] = new_record

            if normalize_year_value(year) == normalize_year_value(current_year):
                other_ids = join_distinct_values([other.get("id_value") for other in other_rows])
                if other_ids:
                    item["eid_direct"] = other_ids
                    post_eid_filled_rows += 1

    return {
        "post_changed_rows": post_changed_rows,
        "post_eid_filled_rows": post_eid_filled_rows,
    }


def process_detail_sheet(ws) -> dict:
    header_map = build_header_map(ws)

    match_type_col = find_col(header_map, [MATCH_TYPE_COL], True, "匹配类型字段")
    match_key_col = find_col(header_map, [MATCH_KEY_COL], True, "历年匹配key字段")
    remark_col = find_col(header_map, REMARK_COL_ALIASES, False, "专业备注字段")
    major_label_col = find_col(header_map, MAJOR_LABEL_COL_ALIASES, False, "专业标签字段")
    year_col = find_col(header_map, YEAR_COL_ALIASES, True, "年份字段")
    id_col = find_col(header_map, ID_COL_ALIASES, False, "编号字段")

    # 只把最终字段写进工作簿；record_direct/eid_direct 仅在字典中做中间运算。
    # 避免先写两列、保存前又删除两列的额外开销。
    out_cols = ensure_columns(ws, [MATCH_WORD_COL, THIRD_KEY_COL, THIRD_TYPE_COL, THIRD_RESULT_COL, THIRD_SIM_COL])
    match_word_col = out_cols[MATCH_WORD_COL]

    if CLEAR_OLD_OUTPUT_VALUES:
        clear_output_columns(ws, [match_word_col, out_cols[THIRD_KEY_COL], out_cols[THIRD_TYPE_COL], out_cols[THIRD_RESULT_COL], out_cols[THIRD_SIM_COL]])

    direct_rows = []
    years_in_order = []
    years_seen = set()

    # 1) 只对 direct_key 行生成 match_word，并缓存 direct 新 key。
    for row_idx in range(2, ws.max_row + 1):
        match_type = normalize_value(ws.cell(row=row_idx, column=match_type_col).value)
        if match_type != MATCH_TYPE_DIRECT_VALUE:
            continue

        base_key = ws.cell(row=row_idx, column=match_key_col).value
        remark_value = ws.cell(row=row_idx, column=remark_col).value if remark_col else ""
        major_label_value = ws.cell(row=row_idx, column=major_label_col).value if major_label_col else ""
        year_value = normalize_year_value(ws.cell(row=row_idx, column=year_col).value)
        id_value = ws.cell(row=row_idx, column=id_col).value if id_col else None

        match_word = enrich_match_word_by_major_label(extract_match_word(remark_value), major_label_value)
        ws.cell(row=row_idx, column=match_word_col, value=match_word if match_word else None)

        direct_key = compose_direct_match_key(base_key, match_word)

        direct_rows.append({
            "row_idx": row_idx,
            "year": year_value,
            "base_key": normalize_key_part(base_key),
            "match_word": normalize_value(match_word),
            "direct_key": direct_key,
            "id_value": id_value,
            "record_direct": "",
            "eid_direct": "",
        })

        if year_value and year_value not in years_seen:
            years_seen.add(year_value)
            years_in_order.append(year_value)

    if not direct_rows:
        return {
            "direct_rows": 0,
            "matched_rows": 0,
            "eid_filled_rows": 0,
            "post_changed_rows": 0,
            "post_eid_filled_rows": 0,
            "main_backfill_rows": {},
            "current_year": "",
        }

    current_year = detect_current_year(years_in_order)

    # 2) 初始 record_direct：按 direct_key = 历年匹配key + match_word集合key 跨年份匹配。
    key_year_counter = Counter()
    years_for_key = defaultdict(set)
    rows_by_key_year = defaultdict(list)

    for item in direct_rows:
        key = item["direct_key"]
        year = item["year"]
        if not key or not year:
            continue
        key_year_counter[(key, year)] += 1
        years_for_key[key].add(year)
        rows_by_key_year[(key, year)].append(item)

    matched_rows_initial = 0
    for item in direct_rows:
        key = item["direct_key"]
        year = item["year"]
        record = get_record_value_by_year(key, year, key_year_counter, years_for_key, current_year=current_year)
        item["record_direct"] = record
        if record == "matched":
            matched_rows_initial += 1

    # 3) 初始 matched 行：A/当前年回填对应 B/历史年编号。
    eid_filled_rows_initial = 0
    for item in direct_rows:
        if normalize_year_value(item["year"]) != normalize_year_value(current_year):
            continue
        if normalize_value(item.get("record_direct")) != "matched":
            continue

        other_items = collect_other_year_items(
            rows_by_key_year=rows_by_key_year,
            years_for_key=years_for_key,
            key=item["direct_key"],
            year=item["year"],
            current_year=current_year,
        )
        eid_value = join_distinct_values([other.get("id_value") for other in other_items])
        if eid_value:
            item["eid_direct"] = eid_value
            eid_filled_rows_initial += 1

    # 4) 新增二次规则：按同一历年匹配key修正 unique / 非 matched 的 record_direct 和 eid_direct。
    post_stats = apply_direct_record_post_rules(direct_rows, current_year)

    # 5) 写回副表单，并收集 A/当前年数据回填主表。
    matched_rows_final = 0
    eid_filled_rows_final = 0
    main_backfill_rows = {}

    for item in direct_rows:
        record = normalize_value(item.get("record_direct"))
        eid_value = normalize_value(item.get("eid_direct"))
        standardized, score = standardize_third_record(record)
        ridx = item['row_idx']
        ws.cell(row=ridx, column=out_cols[THIRD_KEY_COL], value=item['direct_key'])
        ws.cell(row=ridx, column=out_cols[THIRD_TYPE_COL], value=standardized)
        ws.cell(row=ridx, column=out_cols[THIRD_RESULT_COL], value=eid_value if eid_value else None)
        if score is not None:
            c = ws.cell(row=ridx, column=out_cols[THIRD_SIM_COL], value=score)
            c.number_format = '0%'

        if record == "matched":
            matched_rows_final += 1
        if eid_value:
            eid_filled_rows_final += 1

        if normalize_year_value(item.get("year")) == normalize_year_value(current_year):
            merge_main_backfill_map(
                target=main_backfill_rows,
                id_value=item.get("id_value"),
                match_word=item.get("match_word"),
                record_direct=record,
                eid_direct=eid_value,
                third_key=item['direct_key'],
                third_similarity=score,
            )

    # 6) 刷新筛选范围。
    if ws.max_row >= 1 and ws.max_column >= 1:
        ws.auto_filter.ref = ws.dimensions
        ws.freeze_panes = "A2"

    return {
        "direct_rows": len(direct_rows),
        "matched_rows": matched_rows_final,
        "eid_filled_rows": eid_filled_rows_final,
        "post_changed_rows": post_stats.get("post_changed_rows", 0),
        "post_eid_filled_rows": post_stats.get("post_eid_filled_rows", 0),
        "main_backfill_rows": main_backfill_rows,
        "current_year": current_year,
    }


def delete_existing_columns_by_header(ws, header_names):
    """按表头删除旧列；合并连续列为一次删除，减少大数据工作表移位次数。"""
    targets = {normalize_header(x) for x in header_names if normalize_header(x)}
    if not targets:
        return
    cols = sorted(cell.column for cell in ws[1] if normalize_header(cell.value) in targets)
    if not cols:
        return
    runs = []
    start = prev = cols[0]
    for idx in cols[1:]:
        if idx == prev + 1:
            prev = idx
        else:
            runs.append((start, prev - start + 1))
            start = prev = idx
    runs.append((start, prev - start + 1))
    for start, count in reversed(runs):
        ws.delete_cols(start, count)


def get_main_sheet(wb):
    """取主表：优先取第一个不是关系明细 Sheet 的工作表。"""
    for ws in wb.worksheets:
        if ws.title not in RELATION_DETAIL_SHEETS:
            return ws
    return wb.worksheets[0] if wb.worksheets else None



# 仅用于“最终结果主表”的展示转换；匹配过程仍保留原始 matched/unique/x-y，
# 避免影响 indirect_key 触发条件、关系明细分组、编号回填及统计。
_QUANTITY_RELATION_RE = re.compile(r"\d+\s*-\s*\d+")


def format_first_match_type_for_output(raw_value):
    """第一轮主表展示：任意 x-y -> 1-n；matched / unique 不变。"""
    value = normalize_value(raw_value)
    return "1-n" if _QUANTITY_RELATION_RE.fullmatch(value) else value


def format_second_match_type_for_output(raw_value):
    """第二轮主表展示：matched -> 1-1；其他 x-y -> 1-n；unique 不变。"""
    value = normalize_value(raw_value)
    if value == "matched":
        return "1-1"
    return "1-n" if _QUANTITY_RELATION_RE.fullmatch(value) else value


def standardize_main_first_second_types(ws) -> dict:
    """仅转换最终输出的主工作表，不修改关系明细 Sheet 和内部匹配状态。"""
    if ws is None or ws.max_row < 2:
        return {"first_changed": 0, "second_changed": 0}
    headers = build_header_map(ws)
    first_col = headers.get(FIRST_TYPE_COL)
    second_col = headers.get(SECOND_TYPE_COL)
    first_changed = second_changed = 0
    if first_col is None and second_col is None:
        return {"first_changed": 0, "second_changed": 0}

    cell_at = ws.cell
    for row_idx in range(2, ws.max_row + 1):
        if first_col is not None:
            cell = cell_at(row=row_idx, column=first_col)
            original = cell.value
            if original is not None:
                new_value = format_first_match_type_for_output(original)
                if new_value != original:
                    cell.value = new_value
                    first_changed += 1
        if second_col is not None:
            cell = cell_at(row=row_idx, column=second_col)
            original = cell.value
            if original is not None:
                new_value = format_second_match_type_for_output(original)
                if new_value != original:
                    cell.value = new_value
                    second_changed += 1
    return {"first_changed": first_changed, "second_changed": second_changed}


def backfill_direct_fields_to_main_sheet(wb, main_backfill_rows: dict[str, dict[str, str]]) -> dict:
    """把第三轮 key/type/编号/相似度独立回填主表；旧混合字段最终删除。"""
    main_ws = get_main_sheet(wb)
    if main_ws is None:
        return {'status': 'missing_main_sheet', 'filled_rows': 0, 'missing_ids': len(main_backfill_rows)}

    header_map = build_header_map(main_ws)
    id_col = find_col(header_map, ID_COL_ALIASES, False, '主表编号字段')
    needed = [MATCH_WORD_COL, THIRD_KEY_COL, THIRD_TYPE_COL, THIRD_RESULT_COL, THIRD_SIM_COL]
    out_cols = ensure_columns(main_ws, needed)

    if id_col is None:
        return {'status': 'missing_id_col', 'filled_rows': 0, 'missing_ids': len(main_backfill_rows)}

    # 只建索引一次，避免一个编号在所有主表行中逐行查找。
    id_to_rows = defaultdict(list)
    for row_idx, cells in enumerate(main_ws.iter_rows(min_row=2, min_col=id_col, max_col=id_col, values_only=True), start=2):
        row_id = normalize_value(cells[0])
        if row_id:
            id_to_rows[row_id].append(row_idx)

    filled_rows = 0
    missing_ids = 0
    for row_id, values in main_backfill_rows.items():
        targets = id_to_rows.get(normalize_value(row_id), [])
        if not targets:
            missing_ids += 1
            continue
        raw_record = values.get(RECORD_DIRECT_COL, '')
        # 每个主表编号一般只对应一个第三轮状态，若跨关系 Sheet 出现多个，优先级：matched > 1-1 > 1-n > unique。
        states = [standardize_third_record(x)[0] for x in str(raw_record).split(';') if x]
        if 'matched' in states:
            state = 'matched'
        elif '1-1' in states:
            state = '1-1'
        elif '1-n' in states:
            state = '1-n'
        elif 'unique' in states:
            state = 'unique'
        else:
            state = states[0] if states else ''

        similarity = values.get(THIRD_SIM_COL)
        if state not in {'matched', '1-1'}:
            similarity = None

        for row_idx in targets:
            main_ws.cell(row=row_idx, column=out_cols[MATCH_WORD_COL]).value = values.get(MATCH_WORD_COL) or None
            main_ws.cell(row=row_idx, column=out_cols[THIRD_KEY_COL]).value = values.get(THIRD_KEY_COL) or None
            main_ws.cell(row=row_idx, column=out_cols[THIRD_TYPE_COL]).value = state or None
            main_ws.cell(row=row_idx, column=out_cols[THIRD_RESULT_COL]).value = values.get(EID_DIRECT_COL) or None
            sim_cell = main_ws.cell(row=row_idx, column=out_cols[THIRD_SIM_COL])
            if similarity is not None:
                sim_cell.value = similarity
                sim_cell.number_format = '0%'
            else:
                sim_cell.value = None
            filled_rows += 1

    if main_ws.max_row >= 1:
        main_ws.auto_filter.ref = main_ws.dimensions
        main_ws.freeze_panes = 'A2'
    return {'status':'ok', 'sheet': main_ws.title, 'filled_rows':filled_rows, 'missing_ids':missing_ids}



def process_workbook(input_file: str, output_dir: str, output_suffix: str = OUTPUT_SUFFIX) -> dict:
    print("=" * 100)
    print(f"处理文件：{input_file}")

    keep_vba = str(input_file).lower().endswith(".xlsm")
    wb = load_workbook(input_file, keep_vba=keep_vba)

    stats = {}
    workbook_main_backfill = {}
    for sheet_name in RELATION_DETAIL_SHEETS:
        if sheet_name not in wb.sheetnames:
            stats[sheet_name] = {"status": "missing"}
            print(f"[WARN] 缺少关系明细 Sheet，已跳过：{sheet_name}")
            continue

        ws = wb[sheet_name]
        try:
            sheet_stats = process_detail_sheet(ws)
            sheet_stats["status"] = "ok"
            stats[sheet_name] = sheet_stats

            for row_id, values in sheet_stats.get("main_backfill_rows", {}).items():
                merge_main_backfill_map(
                    target=workbook_main_backfill,
                    id_value=row_id,
                    match_word=values.get(MATCH_WORD_COL, ""),
                    record_direct=values.get(RECORD_DIRECT_COL, ""),
                    eid_direct=values.get(EID_DIRECT_COL, ""),
                    third_key=values.get(THIRD_KEY_COL, ""),
                    third_similarity=values.get(THIRD_SIM_COL),
                )

            if PRINT_DETAIL_LOG:
                print(
                    f"[OK] {sheet_name}: direct_key行={sheet_stats['direct_rows']}，"
                    f"record_direct=matched行={sheet_stats['matched_rows']}，"
                    f"eid_direct非空行={sheet_stats['eid_filled_rows']}，"
                    f"二次修正record行={sheet_stats.get('post_changed_rows', 0)}，"
                    f"主表待回填编号数={len(sheet_stats.get('main_backfill_rows', {}))}，"
                    f"当前年={sheet_stats['current_year']}"
                )
        except Exception as exc:
            stats[sheet_name] = {"status": "failed", "reason": str(exc)}
            print(f"[FAIL] {sheet_name}: {exc}")
            raise RuntimeError(f"第三次匹配处理失败，表单={sheet_name}：{exc}") from exc

    main_stats = backfill_direct_fields_to_main_sheet(wb, workbook_main_backfill)
    stats["主表回填"] = main_stats
    if PRINT_DETAIL_LOG:
        print(
            f"[OK] 主表回填: 状态={main_stats.get('status')}，"
            f"回填行数={main_stats.get('filled_rows', 0)}，"
            f"未找到编号数={main_stats.get('missing_ids', 0)}"
        )

    # 只在最终输出前删除旧临时列，避免二、三轮运行时失去依赖字段。
    for sheet in wb.worksheets:
        delete_existing_columns_by_header(sheet, LEGACY_COLS)
        if sheet.max_row >= 1:
            sheet.auto_filter.ref = sheet.dimensions

    # 只有三轮匹配、关系明细处理和临时列清理全部完成后，才统一变更主表展示值。
    # 如提前修改 x-y/matched，会影响前序匹配、统计和候选 ID 的判断。
    type_stats = standardize_main_first_second_types(get_main_sheet(wb))
    stats["主表匹配类型展示转换"] = type_stats
    if PRINT_DETAIL_LOG:
        print(
            f"[OK] 主表匹配类型展示转换：第一匹配类型变更 {type_stats['first_changed']} 行，"
            f"第二次匹配类型变更 {type_stats['second_changed']} 行"
        )
    out_path = make_output_path(input_file, output_dir, output_suffix)
    wb.save(out_path)
    try:
        wb.close()
    except Exception:
        pass

    print(f"输出文件：{out_path}")
    return {"input": input_file, "output": out_path, "sheets": stats}

def main(
    input_path: str | None = None,
    output_dir: str | None = None,
    output_suffix: str = OUTPUT_SUFFIX,
    current_year_value: str | None = None,
    history_year_value: str | None = None,
):
    """
    主函数路径配置入口。

    你以后主要改这里的 input_path / output_dir 即可：
    - input_path：第一个 A/B 对照脚本输出的 A 文件路径，可以是单个 Excel，也可以是目录；
    - output_dir：后处理结果输出目录；不传时默认等于 input_path。

    参数传入优先级最高；没有传参时，使用下面 main() 内部的默认路径。
    """
    global CURRENT_YEAR_VALUE, HISTORY_YEAR_VALUE

    # =========================
    # 文件输入输出路径配置区
    # =========================
    if input_path is None:
        input_path = r"/Users/bangongyi/Desktop/24年招生计划清洗/Merge/yanyaxi/25-final-test"

    # 默认最终输出目录 = input_path。
    # 这样只跑后处理时，也可以直接把第一个脚本的 A 输出目录作为最终输出目录。
    if output_dir is None:
        output_dir = input_path

    # 需要强制指定年份时，在这里改；留空则自动识别。
    if current_year_value is not None:
        CURRENT_YEAR_VALUE = current_year_value
    if history_year_value is not None:
        HISTORY_YEAR_VALUE = history_year_value

    files = get_input_files(input_path)
    if not files:
        raise ValueError("未找到可处理的 Excel 文件")

    print(f"输入路径：{input_path}")
    print(f"输出目录：{output_dir}")
    print(f"待处理文件数：{len(files)}")

    all_stats = []
    for file_path in files:
        all_stats.append(process_workbook(file_path, output_dir, output_suffix))

    print("\n" + "=" * 100)
    print("全部处理完成")
    print(f"输出目录：{output_dir}")
    return all_stats



def build_arg_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="只对已生成的 A 输出 Excel 做 direct_key + match_word 后处理。",
        formatter_class=argparse.ArgumentDefaultsHelpFormatter,
    )
    parser.add_argument(
        "--input",
        "--input-path",
        dest="input_path",
        default=None,
        help="输入 Excel 文件或目录；不传时使用脚本内默认路径。",
    )
    parser.add_argument(
        "--output-dir",
        default=None,
        help="输出目录；不传时默认等于输入路径。",
    )
    parser.add_argument(
        "--output-suffix",
        default=OUTPUT_SUFFIX,
        help="输出文件后缀。",
    )
    parser.add_argument(
        "--current-year",
        default=None,
        help="当前年/A文件年份；留空自动识别最大年份。",
    )
    parser.add_argument(
        "--history-year",
        default=None,
        help="历史年/B文件年份；留空自动识别非当前年。",
    )
    parser.add_argument(
        "--no-clear-old",
        action="store_true",
        help="不清空旧的 match_word/record_direct/eid_direct 列内容。",
    )
    parser.add_argument(
        "--quiet",
        action="store_true",
        help="少打印每个 Sheet 的详细处理统计。",
    )
    return parser


def cli(argv=None):
    args = build_arg_parser().parse_args(argv)

    global CLEAR_OLD_OUTPUT_VALUES, PRINT_DETAIL_LOG
    if args.no_clear_old:
        CLEAR_OLD_OUTPUT_VALUES = False
    if args.quiet:
        PRINT_DETAIL_LOG = False

    return main(
        input_path=args.input_path,
        output_dir=args.output_dir,
        output_suffix=args.output_suffix,
        current_year_value=args.current_year,
        history_year_value=args.history_year,
    )


if __name__ == "__main__":
    cli()
