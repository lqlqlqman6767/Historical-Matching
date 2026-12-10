# -*- coding: utf-8 -*-
"""
一键流程入口：只保留最终处理文件，不保留中间文件。

支持两种运行方式：
1）命令行传参运行（推荐）：
   python run_all_pipeline.py --a-dir "/path/25" --b-dir "/path/24" --output-dir "/path/out"
   兼容：--output-a-dir 可作为 --output-dir 的别名
2）不传参数运行：继续使用下方 DEFAULT_* 默认路径。

流程：
1）先运行第一个脚本：A/B 历年招生计划目录批量对照；
   但 A 文件第一步结果先写入临时目录，不直接写入最终目录。
2）再运行新增后处理：只处理三个关系明细 Sheet 中 匹配类型=direct_key 的数据，
   生成 match_word、record_direct、eid_direct。
3）后处理结果输出到 OUTPUT_A_DIR / --output-dir。
4）自动删除第 1 步临时目录，所以最终目录里只保留最终处理文件。
"""

from __future__ import annotations

import argparse
import shutil
import tempfile
from pathlib import Path
from openpyxl import load_workbook

import ab_compare_first_script as ab
import run_relation_direct_match as direct_match


# =========================
# 默认配置区：不传命令行参数时使用
# =========================
DEFAULT_A_DIR = r"C:\Users\kaopuai\PycharmProjects\WelcomeScreen\ABC\output\广东\1796817225安徽2026招生计划1209_41_补充26分数_eric.xlsx"



DEFAULT_B_DIR = r"C:\Users\kaopuai\PycharmProjects\WelcomeScreen\ABC\output\广东\1789394530安徽2025招生计划-0914-修正分数_eric.xlsx"
# 两个新增历年数据路径，留空表示不启用；示例主文件 27 年，依次填写 26/25/24 三个目录
DEFAULT_B_DIR_2 = ""
DEFAULT_B_DIR_3 = ""



DEFAULT_HISTORY_YEAR_VALUE_2 = ""
DEFAULT_HISTORY_YEAR_VALUE_3 = ""
DEFAULT_OUTPUT_DIR = r"C:\Users\kaopuai\PycharmProjects\WelcomeScreen\relation_latest_cli_2_2\output"

DEFAULT_CURRENT_YEAR_VALUE = ""
DEFAULT_HISTORY_YEAR_VALUE = ""
DEFAULT_FINAL_OUTPUT_SUFFIX = "-final"
DEFAULT_MAX_WORKERS = 2
DEFAULT_DELETE_TEMP_OUTPUT = True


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


def run_single_history_pipeline(
    a_dir: str = DEFAULT_A_DIR,
    b_dir: str = DEFAULT_B_DIR,
    output_dir: str = DEFAULT_OUTPUT_DIR,
    current_year_value: str = DEFAULT_CURRENT_YEAR_VALUE,
    history_year_value: str = DEFAULT_HISTORY_YEAR_VALUE,
    final_output_suffix: str = DEFAULT_FINAL_OUTPUT_SUFFIX,
    delete_temp_output: bool = DEFAULT_DELETE_TEMP_OUTPUT,
    max_workers: int = DEFAULT_MAX_WORKERS,
):
    """一键运行完整流程。"""
    if not a_dir:
        raise ValueError("A目录不能为空，请通过 --a-dir 指定。")
    if not b_dir:
        raise ValueError("B目录不能为空，请通过 --b-dir 指定。")
    if not output_dir:
        raise ValueError("输出目录不能为空，请通过 --output-dir 指定。")

    final_output_dir = Path(output_dir)
    final_output_dir.mkdir(parents=True, exist_ok=True)

    temp_parent = final_output_dir.parent if final_output_dir.parent.exists() else Path(tempfile.gettempdir())
    temp_a_output_dir = Path(tempfile.mkdtemp(prefix="_tmp_ab_compare_", dir=str(temp_parent)))

    print("=" * 100)
    print("本次运行模式：只保留最终处理文件")
    print(f"A_DIR = {a_dir}")
    print(f"B_DIR = {b_dir}")
    print(f"最终输出目录 = {final_output_dir}")
    print(f"临时中间目录 = {temp_a_output_dir}")
    print(f"最终文件后缀 = {final_output_suffix}")
    print(f"MAX_WORKERS = {max_workers}")
    print("说明：第 1 步结果只会临时保存，后处理完成后会自动删除。")

    try:
        # =========================
        # 第一个脚本运行参数写入
        # =========================
        ab.A_DIR = a_dir
        ab.B_DIR = b_dir

        # 关键：第一个脚本的 A 输出不直接放最终目录，而是放临时目录。
        ab.OUTPUT_A_DIR = str(temp_a_output_dir)

        # B 文件不保存输出，所以不需要配置 B 输出路径。
        ab.ENABLE_SAVE_B_OUTPUT = False
        ab.OUTPUT_B_DIR = ""

        # 不生成目录匹配报告，所以不需要配置报告输出路径。
        ab.ENABLE_SAVE_REPORT = False
        ab.REPORT_OUTPUT_DIR = ""

        # 并行运行。ab_compare_first_script.py 已支持把父进程配置传给子进程。
        ab.MAX_WORKERS = int(max_workers)

        print("\n" + "=" * 100)
        print("第 1 步：运行 A/B 历年招生计划目录批量对照脚本")
        print("=" * 100)
        print(f"A_DIR = {ab.A_DIR}")
        print(f"B_DIR = {ab.B_DIR}")
        print(f"第 1 步临时 A 输出目录 = {ab.OUTPUT_A_DIR}")
        print(f"第 1 步处理模式：MAX_WORKERS={ab.MAX_WORKERS}")
        print("B 文件输出：关闭")
        print("目录匹配报告：关闭")
        ab.run_compare_ab_dirs()

        temp_excel_files = [
            p for p in temp_a_output_dir.iterdir()
            if p.is_file() and p.suffix.lower() in {".xlsx", ".xlsm"}
            and not p.name.startswith(("~$", "."))
        ]
        if not temp_excel_files:
            raise ValueError(
                "第 1 步没有在临时目录生成任何 A 输出 Excel 文件。\n"
                f"临时目录：{temp_a_output_dir}\n"
                "请先看第 1 步日志里的成功数量是否为 0；如果不是 0，请检查第 1 步输出目录配置或权限。"
            )
        print(f"第 1 步临时输出文件数：{len(temp_excel_files)}")

        print("\n" + "=" * 100)
        print("第 2 步：处理三个关系明细 Sheet 的 direct_key 数据")
        print("=" * 100)
        print(f"后处理输入目录 = {temp_a_output_dir}")
        print(f"最终输出目录 = {final_output_dir}")

        # 读取第 1 步临时 A 输出目录，最终结果直接输出到 output_dir。
        direct_match.main(
            input_path=str(temp_a_output_dir),
            output_dir=str(final_output_dir),
            output_suffix=final_output_suffix,
            current_year_value=current_year_value,
            history_year_value=history_year_value,
        )

        print("\n" + "=" * 100)
        print("全部完成：最终目录里只保留最终处理文件")
        print(f"最终输出目录：{final_output_dir}")
        return {
            "a_dir": a_dir,
            "b_dir": b_dir,
            "output_dir": str(final_output_dir),
            "temp_dir": str(temp_a_output_dir),
        }

    finally:
        if delete_temp_output and temp_a_output_dir.exists():
            shutil.rmtree(temp_a_output_dir, ignore_errors=True)
            print(f"[清理] 已删除临时中间目录：{temp_a_output_dir}")
        elif temp_a_output_dir.exists():
            print(f"[保留] 临时中间目录未删除：{temp_a_output_dir}")


def _get_history_year_from_b_dir(b_dir: str) -> str:
    """读取 B 目录真实 Excel 年份，不依赖文件名/目录名，也避免跨年混合。"""
    b_map, problems = ab.scan_dir_by_province(b_dir, 'B目录')
    files = sorted({p for file_list in b_map.values() for p in file_list})
    if not files:
        raise ValueError(f'历史目录没有可识别省份的 Excel：{b_dir}')
    years = set()
    for file in files:
        wb = load_workbook(file, read_only=True, data_only=True)
        try:
            ws = wb[ab.SHEET_NAME] if ab.SHEET_NAME else wb.active
            headers = [str(v).strip() if v is not None else '' for v in next(ws.iter_rows(min_row=1, max_row=1, values_only=True))]
            index = next((headers.index(h) for h in ('年份', 'year', 'Year') if h in headers), None)
            if index is None:
                raise ValueError(f'历史文件缺少年份列：{file}')
            # 快速识别 B 年份：找到首个有效年份立即停止，避免历史目录全量重复扫描。
            # 正式配对时 ab_compare_first_script 会对本省 B 的每条数据重新严格核验年份。
            first_year = ''
            for row in ws.iter_rows(min_row=2, min_col=index + 1, max_col=index + 1, values_only=True):
                value = direct_match.normalize_year_value(row[0])
                if value:
                    first_year = value
                    break
            if not first_year:
                raise ValueError(f'历史文件年份字段全空：{file}')
            years.add(first_year)
        finally:
            wb.close()
    if len(years) != 1:
        raise ValueError(f'历史目录的文件年份不统一：{b_dir}, 年份={sorted(years)}')
    return next(iter(years))


def run_pipeline(
    a_dir: str = DEFAULT_A_DIR,
    b_dir: str = DEFAULT_B_DIR,
    output_dir: str = DEFAULT_OUTPUT_DIR,
    current_year_value: str = DEFAULT_CURRENT_YEAR_VALUE,
    history_year_value: str = DEFAULT_HISTORY_YEAR_VALUE,
    final_output_suffix: str = DEFAULT_FINAL_OUTPUT_SUFFIX,
    delete_temp_output: bool = DEFAULT_DELETE_TEMP_OUTPUT,
    max_workers: int = DEFAULT_MAX_WORKERS,
    b_dir_2: str = DEFAULT_B_DIR_2,
    b_dir_3: str = DEFAULT_B_DIR_3,
    history_year_value_2: str = DEFAULT_HISTORY_YEAR_VALUE_2,
    history_year_value_3: str = DEFAULT_HISTORY_YEAR_VALUE_3,
):
    """主年度 A 分别与最多三个 B 年度匹配，每年独立生成结果，不做年份间拼接。"""
    inputs = [
        (b_dir, history_year_value),
        (b_dir_2, history_year_value_2),
        (b_dir_3, history_year_value_3),
    ]
    selected = [(directory, yr) for directory, yr in inputs if directory]
    if not selected:
        raise ValueError('至少提供一个历史目录 --b-dir')

    reports = []
    used_years = set()
    for idx, (hist_dir, expected_year) in enumerate(selected, start=1):
        true_year = _get_history_year_from_b_dir(hist_dir)
        if expected_year and direct_match.normalize_year_value(expected_year) != true_year:
            raise ValueError(f'第{idx}个历史目录的实际年份={true_year}，但手工指定为{expected_year}，已停止防止错年')
        if true_year in used_years:
            raise ValueError(f'历史年份{true_year}被重复配置，可能会互相覆盖结果；请检查三个B目录')
        used_years.add(true_year)
        print(f'\n######## 处理历史年份 {true_year} ({idx}/{len(selected)}) ########')
        result = run_single_history_pipeline(
            a_dir=a_dir,
            b_dir=hist_dir,
            output_dir=output_dir,
            current_year_value=current_year_value,
            history_year_value=true_year,
            final_output_suffix=f'{final_output_suffix}_vs_{true_year}',
            delete_temp_output=delete_temp_output,
            max_workers=max_workers,
        )
        reports.append({'匹配年份':true_year, **result})
    print('\n全部历史年份处理完成：', [x['匹配年份'] for x in reports])
    return reports


def build_arg_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="A/B 历年招生计划对照 + direct_key match_word 二次匹配一键流程。",
        formatter_class=argparse.ArgumentDefaultsHelpFormatter,
    )
    parser.add_argument("--a-dir", default=DEFAULT_A_DIR, help="A目录，当前年数据目录，例如 2025 年数据目录。")
    parser.add_argument("--b-dir", default=DEFAULT_B_DIR, help="B历史目录1，例如26年")
    parser.add_argument("--b-dir-2", default=DEFAULT_B_DIR_2, help="B历史目录2，例如25年；留空不处理")
    parser.add_argument("--b-dir-3", default=DEFAULT_B_DIR_3, help="B历史目录3，例如24年；留空不处理")
    parser.add_argument("--output-dir", "--output-a-dir", dest="output_dir", default=DEFAULT_OUTPUT_DIR, help="最终输出目录，只保存最终 Excel；兼容旧参数 --output-a-dir。")
    parser.add_argument("--current-year", default=DEFAULT_CURRENT_YEAR_VALUE, help="当前年/A文件年份；留空自动识别最大年份。")
    parser.add_argument("--history-year", default=DEFAULT_HISTORY_YEAR_VALUE, help="历史目录1对应年份；留空读取B文件年份列")
    parser.add_argument("--history-year-2", default=DEFAULT_HISTORY_YEAR_VALUE_2, help="历史目录2对应年份")
    parser.add_argument("--history-year-3", default=DEFAULT_HISTORY_YEAR_VALUE_3, help="历史目录3对应年份")
    parser.add_argument("--output-suffix", default=DEFAULT_FINAL_OUTPUT_SUFFIX, help="最终输出文件后缀。")
    parser.add_argument("--max-workers", type=int, default=DEFAULT_MAX_WORKERS, help="并行处理省份数量；内存压力大时设为 1。")
    parser.add_argument(
        "--keep-temp",
        action="store_true",
        help="保留第 1 步临时中间目录，便于排查问题；默认运行结束后删除。",
    )
    return parser


def main(argv=None):
    args = build_arg_parser().parse_args(argv)
    return run_pipeline(
        a_dir=args.a_dir,
        b_dir=args.b_dir,
        b_dir_2=args.b_dir_2,
        b_dir_3=args.b_dir_3,
        history_year_value_2=args.history_year_2,
        history_year_value_3=args.history_year_3,
        output_dir=args.output_dir,
        current_year_value=args.current_year,
        history_year_value=args.history_year,
        final_output_suffix=args.output_suffix,
        delete_temp_output=not args.keep_temp,
        max_workers=args.max_workers,
    )


if __name__ == "__main__":
    main()
