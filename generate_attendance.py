#!/usr/bin/env python3
"""月度考勤生成程序。

适合两种用法：
1. 新手直接运行本文件，按提示输入交接班记录文件名。
2. 熟悉命令行的用户通过参数指定文件、模板、输出路径。

程序会尽量保留 Excel 模板的格式、公式、工作表和打印设置，只改配置中
指定的考勤日期区域，例如：考勤表!D5:AH40。
"""

from __future__ import annotations

import argparse
import calendar
import csv
import json
import os
import re
import urllib.error
import urllib.request
from collections import defaultdict
from datetime import datetime, timedelta
from pathlib import Path
from typing import Any

import sys

# APP_DIR 是本程序所在文件夹的绝对路径。无论用户从哪里启动程序，
# 默认模板、配置、输出文件都会基于这个目录查找和生成。
APP_DIR = Path(__file__).resolve().parent
VENDOR_DIR = APP_DIR / "_vendor"
if VENDOR_DIR.exists():
    sys.path.insert(0, str(VENDOR_DIR))

from openpyxl import Workbook, load_workbook
from openpyxl.utils.cell import column_index_from_string, get_column_letter


EXCEL_EPOCH = datetime(1899, 12, 30)
DEFAULT_CONFIG = "attendance_config.json"
DEFAULT_TEMPLATE = "考勤表模板.xlsx"
DIR_TEMPLATES = "01_模板"
DIR_HANDOVER = "02_交接班记录"
DIR_OUTPUTS = "03_生成结果"
DIR_REPORTS = "04_统计报告"
DIR_LOGS = "05_运行日志"


def clean_input_path(text: str) -> str:
    """Remove spaces and quote characters often copied from Terminal/CMD."""

    return text.strip().strip('"').strip("'").strip()


def standard_dirs(base_dir: Path) -> dict[str, Path]:
    """Return the standard absolute folders used by the portable package."""

    return {
        "templates": base_dir / DIR_TEMPLATES,
        "handover": base_dir / DIR_HANDOVER,
        "outputs": base_dir / DIR_OUTPUTS,
        "reports": base_dir / DIR_REPORTS,
        "logs": base_dir / DIR_LOGS,
    }


def ensure_standard_dirs(base_dir: Path) -> dict[str, Path]:
    """Create standard folders and return their absolute paths."""

    dirs = standard_dirs(base_dir)
    for folder in dirs.values():
        folder.mkdir(parents=True, exist_ok=True)
    return dirs


def resolve_path(
    base_dir: Path,
    value: str | None,
    default: str | None = None,
    search_dirs: list[Path] | None = None,
) -> Path | None:
    """Return an absolute path for either an absolute or relative user input.

    If a relative path does not exist in the app root, search_dirs are checked.
    This lets users type only a file name while keeping templates and handover
    records in separate folders.
    """

    raw = clean_input_path(value or default or "")
    if not raw:
        return None
    path = Path(raw).expanduser()
    if path.is_absolute():
        return path.resolve()

    root_candidate = (base_dir / path).resolve()
    if root_candidate.exists():
        return root_candidate

    for folder in search_dirs or []:
        candidate = (folder / path).resolve()
        if candidate.exists():
            return candidate

    path = root_candidate
    return path.resolve()


def load_config(path: Path) -> dict[str, Any]:
    if not path.exists():
        raise FileNotFoundError(f"找不到配置文件：{path}")
    with path.open("r", encoding="utf-8") as f:
        return json.load(f)


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="根据交接班记录和考勤模板生成当月考勤表。",
        epilog=(
            "示例：python generate_attendance.py --handover "
            "\"2026年6月交接班记录.xlsx\""
        ),
    )
    parser.add_argument(
        "--handover",
        help="当月交接班记录，例如：2026年6月交接班记录.xlsx",
    )
    parser.add_argument(
        "--template",
        default=DEFAULT_TEMPLATE,
        help="考勤模板文件，默认使用当前目录的 x 月模板。",
    )
    parser.add_argument("--output", help="输出文件路径；不填则自动生成。")
    parser.add_argument("--year", type=int, help="年份；不填则从文件名识别。")
    parser.add_argument("--month", type=int, help="月份；不填则从文件名识别。")
    parser.add_argument(
        "--config",
        default=DEFAULT_CONFIG,
        help=f"配置文件路径，默认 {DEFAULT_CONFIG}。",
    )
    return parser.parse_args()


def prompt_for_missing_args(args: argparse.Namespace, base_dir: Path) -> argparse.Namespace:
    """Ask simple questions when the script is launched without parameters."""

    print("\n月度考勤生成程序")
    print("推荐把模板放 01_模板，把交接班记录放 02_交接班记录。")
    print("直接按回车会使用括号里的默认值。\n")

    if not args.handover:
        args.handover = input("请输入交接班记录文件名或完整路径：").strip()
    if not args.handover:
        raise ValueError("必须提供交接班记录文件，例如：2026年6月交接班记录.xlsx")

    template_default = args.template or DEFAULT_TEMPLATE
    prompt = f"请输入模板文件名或完整路径 [{template_default}]："
    template_text = input(prompt).strip()
    args.template = template_text or template_default

    output_text = input("请输入输出文件名或完整路径 [自动生成]：").strip()
    args.output = output_text or args.output

    print(f"\n当前文件夹：{base_dir}")
    print("正在生成，请稍等...\n")
    return args


def infer_year_month(handover_path: Path, year: int | None, month: int | None) -> tuple[int, int]:
    if year and month:
        return year, month

    text = handover_path.name
    match = re.search(r"(?P<year>\d{4})年.*?(?P<month>\d{1,2})月", text)
    if not match and (year is None or month is None):
        raise ValueError("无法从交接班记录文件名识别年月，请使用 --year 和 --month 指定。")

    inferred_year = int(match.group("year")) if match else year
    inferred_month = int(match.group("month")) if match else month
    final_year = year or inferred_year
    final_month = month or inferred_month
    if not (1 <= int(final_month) <= 12):
        raise ValueError(f"月份不正确：{final_month}")
    return int(final_year), int(final_month)


def normalize_month_key(year: int, month: int) -> str:
    return f"{year:04d}-{month:02d}"


def parse_day(value: Any) -> int | None:
    if value is None:
        return None
    if isinstance(value, datetime):
        return value.day
    if isinstance(value, (int, float)):
        return (EXCEL_EPOCH + timedelta(days=int(value))).day
    text = str(value).strip()
    if not text:
        return None
    for fmt in ("%Y-%m-%d", "%Y/%m/%d", "%Y年%m月%d日"):
        try:
            return datetime.strptime(text, fmt).day
        except ValueError:
            pass
    if text.isdigit():
        return int(text)
    raise ValueError(f"无法识别日期：{value!r}")


def parse_config_days(values: list[Any], year: int, month: int) -> set[int]:
    days: set[int] = set()
    for value in values:
        if isinstance(value, int):
            days.add(value)
            continue
        text = str(value).strip()
        if not text:
            continue
        if text.isdigit():
            days.add(int(text))
            continue
        for fmt in ("%Y-%m-%d", "%Y/%m/%d", "%Y年%m月%d日"):
            try:
                date = datetime.strptime(text, fmt)
                if date.year == year and date.month == month:
                    days.add(date.day)
                break
            except ValueError:
                pass
    return days


def split_people(value: Any) -> list[str]:
    if value is None:
        return []
    text = str(value).strip()
    if not text or text == "/":
        return []
    for sep in ("，", "、", "；", ";", "\n", "\r"):
        text = text.replace(sep, "/")
    return [item.strip() for item in text.split("/") if item.strip()]


def first_sheet(workbook):
    return workbook[workbook.sheetnames[0]]


def build_records(handover_path: Path, config: dict[str, Any], year: int, month: int):
    if not handover_path.exists():
        raise FileNotFoundError(f"找不到交接班记录：{handover_path}")

    # data_only=True 读取 Excel 显示值，避免把公式本身当成日期或姓名。
    wb = load_workbook(handover_path, data_only=True)
    ws = first_sheet(wb)
    cols = config["source_columns"]
    date_col = column_index_from_string(cols["date"])
    shift_col = column_index_from_string(cols["shift"])
    on_duty_col = column_index_from_string(cols["on_duty"])
    backup_col = column_index_from_string(cols["backup"])
    shift_marks = config["shift_marks"]

    by_day = defaultdict(lambda: defaultdict(lambda: {"actual": [], "backup": False}))
    warnings: list[str] = []

    for row in range(2, ws.max_row + 1):
        day = parse_day(ws.cell(row, date_col).value)
        shift = ws.cell(row, shift_col).value
        if day is None or not shift:
            continue
        if day < 1 or day > calendar.monthrange(year, month)[1]:
            warnings.append(f"源表第 {row} 行日期不在本月范围内，已忽略：{day}")
            continue

        shift_text = str(shift).strip()
        mark = shift_marks.get(shift_text)
        if not mark:
            warnings.append(f"源表第 {row} 行班次未配置，已忽略：{shift_text}")
            continue

        for name in split_people(ws.cell(row, on_duty_col).value):
            by_day[day][name]["actual"].append(mark)
        for name in split_people(ws.cell(row, backup_col).value):
            by_day[day][name]["backup"] = True

    return by_day, warnings


def merged_value(ws, row: int, col: int):
    """Read a value from a normal or merged cell.

    模板中人员姓名通常是上下两行合并的。openpyxl 只在合并区域左上角
    单元格保存值，所以这里要主动回到合并区域左上角读取姓名。
    """

    cell = ws.cell(row, col)
    if cell.value is not None:
        return cell.value
    for merged_range in ws.merged_cells.ranges:
        if (
            merged_range.min_row <= row <= merged_range.max_row
            and merged_range.min_col <= col <= merged_range.max_col
        ):
            return ws.cell(merged_range.min_row, merged_range.min_col).value
    return None


def is_weekend(year: int, month: int, day: int) -> bool:
    return calendar.weekday(year, month, day) >= 5


def default_output_path(template_path: Path, year: int, month: int) -> Path:
    name = f"{year}年{month}月考勤表.xlsx"
    return APP_DIR / DIR_OUTPUTS / f"{year}年{month:02d}月" / name


def fix_external_references(wb, local_sheet_names: set[str]) -> int:
    """Convert formulas like ='[1]Sheet'!A1 to ='Sheet'!A1.

    Some templates created by copying sheets from another workbook keep an
    external workbook token in formulas. Excel may treat those as broken links
    after the workbook is regenerated. Only formulas whose sheet name exists in
    the current workbook are rewritten.
    """

    fixed = 0
    pattern = re.compile(r"'\[[^\]]+\]([^']+)'!")
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                formula = cell.value
                if not (isinstance(formula, str) and formula.startswith("=")):
                    continue

                def repl(match: re.Match[str]) -> str:
                    sheet_name = match.group(1)
                    if sheet_name in local_sheet_names:
                        return f"'{sheet_name}'!"
                    return match.group(0)

                rewritten = pattern.sub(repl, formula)
                if rewritten != formula:
                    cell.value = rewritten
                    fixed += 1
    return fixed


def generate(
    handover_path: Path,
    template_path: Path,
    output_path: Path,
    config: dict[str, Any],
    year: int,
    month: int,
) -> dict[str, Any]:
    records, warnings = build_records(handover_path, config, year, month)
    if not template_path.exists():
        raise FileNotFoundError(f"找不到考勤模板：{template_path}")

    wb = load_workbook(template_path)
    sheet_name = config["sheet_name"]
    if sheet_name not in wb.sheetnames:
        raise KeyError(f"模板中找不到工作表：{sheet_name}")
    ws = wb[sheet_name]
    fixed_formulas = 0
    if config.get("fix_external_references", True):
        fixed_formulas = fix_external_references(wb, set(wb.sheetnames))

    target = config["target"]
    name_col = column_index_from_string(target["name_col"])
    start_col = column_index_from_string(target["date_start_col"])
    end_col = column_index_from_string(target["date_end_col"])
    first_row = int(target["first_person_row"])
    last_row = int(target["last_person_row"])
    days_in_month = calendar.monthrange(year, month)[1]
    month_key = normalize_month_key(year, month)

    holidays = parse_config_days(config.get("holidays", {}).get(month_key, []), year, month)
    extra_workdays = parse_config_days(
        config.get("extra_workdays", {}).get(month_key, []), year, month
    )
    admin_names = {str(name).strip() for name in config.get("admin_names", [])}
    all_source_names = {
        name
        for day_records in records.values()
        for name in day_records.keys()
    }

    filled_shift = 0
    filled_backup = 0
    filled_rest = 0
    filled_admin_workday = 0
    filled_admin_rest = 0
    template_names: set[str] = set()
    person_daily_marks: dict[str, dict[int, str]] = {}
    person_types: dict[str, str] = {}

    # 逐行读取模板姓名。由于模板是两行一人，这里每一行都读取合并后的姓名，
    # 让上下两行得到同样的考勤结果，保持现有表格版式。
    for row in range(first_row, last_row + 1):
        name_value = merged_value(ws, row, name_col)
        name = str(name_value).strip() if name_value else ""
        if name:
            template_names.add(name)
            person_types.setdefault(name, "行政班/专工" if name in admin_names else "倒班人员")

        for col in range(start_col, end_col + 1):
            day = col - start_col + 1
            cell = ws.cell(row, col)
            if not name or day > days_in_month:
                cell.value = None
                continue

            if name in admin_names:
                # 专工/行政班人员不看交接班记录：工作日出勤，周末和节假日休息。
                # 遇到国家调休上班日时，把日期写进 extra_workdays 即可。
                if (is_weekend(year, month, day) and day not in extra_workdays) or day in holidays:
                    cell.value = config["rest_mark"]
                    filled_admin_rest += 1
                else:
                    cell.value = config["admin_workday_mark"]
                    filled_admin_workday += 1
                person_daily_marks.setdefault(name, {})[day] = str(cell.value)
                continue

            # 值班人员：当班优先；没有当班但在备班名单里填备班；都没有则休。
            record = records.get(day, {}).get(name)
            if record and record["actual"]:
                cell.value = record["actual"][0]
                filled_shift += 1
            elif record and record["backup"]:
                cell.value = config["backup_mark"]
                filled_backup += 1
            else:
                cell.value = config["rest_mark"]
                filled_rest += 1
            person_daily_marks.setdefault(name, {})[day] = str(cell.value)

    missing_in_template = sorted(all_source_names - template_names)
    if missing_in_template:
        warnings.append("交接班记录中存在但模板名单没有的人：" + "、".join(missing_in_template))
    if not template_names:
        raise ValueError(
            "模板人员名单为空：请在配置的姓名列中填写人员姓名。默认读取 C 列、从第 5 行到第 40 行。"
        )

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)

    return {
        "output": str(output_path),
        "year": year,
        "month": month,
        "sheet": sheet_name,
        "date_range": f"{get_column_letter(start_col)}{first_row}:{get_column_letter(end_col)}{last_row}",
        "filled_shift": filled_shift,
        "filled_backup": filled_backup,
        "filled_rest": filled_rest,
        "filled_admin_workday": filled_admin_workday,
        "filled_admin_rest": filled_admin_rest,
        "fixed_external_formulas": fixed_formulas,
        "warnings": warnings,
        "person_daily_marks": person_daily_marks,
        "person_types": person_types,
        "days_in_month": days_in_month,
    }


def count_marks(marks: dict[int, str]) -> dict[str, int]:
    counts: dict[str, int] = {}
    for mark in marks.values():
        counts[mark] = counts.get(mark, 0) + 1
    return counts


def create_statistics_report(result: dict[str, Any], reports_dir: Path) -> tuple[Path, Path]:
    """Create a monthly statistics workbook and CSV for easy review."""

    year = result["year"]
    month = result["month"]
    month_dir = reports_dir / f"{year}年{month:02d}月"
    month_dir.mkdir(parents=True, exist_ok=True)

    xlsx_path = month_dir / f"{year}年{month}月考勤生成统计.xlsx"
    csv_path = month_dir / f"{year}年{month}月人员统计.csv"

    stats_wb = Workbook()
    ws = stats_wb.active
    ws.title = "生成汇总"
    summary_rows = [
        ["项目", "数值"],
        ["输出文件", result["output"]],
        ["年月", f"{year}年{month}月"],
        ["写入工作表", result["sheet"]],
        ["写入区域", result["date_range"]],
        ["班次格数", result["filled_shift"]],
        ["备班格数", result["filled_backup"]],
        ["休假格数", result["filled_rest"]],
        ["行政班工作日格数", result["filled_admin_workday"]],
        ["行政班休息日格数", result["filled_admin_rest"]],
        ["自动修复模板外部公式", result["fixed_external_formulas"]],
        ["注意事项", "；".join(result["warnings"]) if result["warnings"] else "无"],
    ]
    for row in summary_rows:
        ws.append(row)
    ws.column_dimensions["A"].width = 24
    ws.column_dimensions["B"].width = 80

    people_ws = stats_wb.create_sheet("人员统计")
    headers = ["姓名", "类型", "夜", "白", "中", "√", "休", "合计"]
    people_ws.append(headers)

    csv_rows = [headers]
    for name in sorted(result["person_daily_marks"].keys()):
        counts = count_marks(result["person_daily_marks"][name])
        row = [
            name,
            result["person_types"].get(name, ""),
            counts.get("夜", 0),
            counts.get("白", 0),
            counts.get("中", 0),
            counts.get("√", 0),
            counts.get("休", 0),
            sum(counts.values()),
        ]
        people_ws.append(row)
        csv_rows.append(row)

    for col in range(1, len(headers) + 1):
        people_ws.column_dimensions[get_column_letter(col)].width = 14

    daily_ws = stats_wb.create_sheet("每日明细")
    daily_ws.append(["姓名", "类型"] + [str(day) for day in range(1, result["days_in_month"] + 1)])
    for name in sorted(result["person_daily_marks"].keys()):
        daily_ws.append(
            [name, result["person_types"].get(name, "")]
            + [result["person_daily_marks"][name].get(day, "") for day in range(1, result["days_in_month"] + 1)]
        )
    daily_ws.column_dimensions["A"].width = 14
    daily_ws.column_dimensions["B"].width = 14

    stats_wb.save(xlsx_path)
    with csv_path.open("w", encoding="utf-8-sig", newline="") as f:
        writer = csv.writer(f)
        writer.writerows(csv_rows)

    return xlsx_path, csv_path


def deepseek_api_key(config: dict[str, Any]) -> str:
    ds_config = config.get("deepseek_check", {})
    direct_key = str(ds_config.get("api_key", "")).strip()
    if direct_key:
        return direct_key
    env_name = str(ds_config.get("api_key_env", "DEEPSEEK_API_KEY")).strip()
    return os.environ.get(env_name, "").strip() if env_name else ""


def build_ai_check_payload(result: dict[str, Any]) -> str:
    """Prepare compact, non-sensitive structured data for AI review."""

    people_summary = []
    for name in sorted(result["person_daily_marks"].keys()):
        counts = count_marks(result["person_daily_marks"][name])
        people_summary.append(
            {
                "name": name,
                "type": result["person_types"].get(name, ""),
                "counts": counts,
                "daily": [
                    result["person_daily_marks"][name].get(day, "")
                    for day in range(1, result["days_in_month"] + 1)
                ],
            }
        )

    payload = {
        "task": "检查月度考勤生成结果是否有明显异常。",
        "rules": [
            "夜班填夜，早班填白，中班填中，备班填√。",
            "倒班人员没有排班、也没有备班时填休。",
            "行政班/专工人员工作日填√，周末和配置节假日填休。",
            "小月不存在的日期列留空。",
            "AI 只做辅助复核，不能替代人工最终确认。",
        ],
        "result_summary": {
            "year": result["year"],
            "month": result["month"],
            "sheet": result["sheet"],
            "date_range": result["date_range"],
            "filled_shift": result["filled_shift"],
            "filled_backup": result["filled_backup"],
            "filled_rest": result["filled_rest"],
            "filled_admin_workday": result["filled_admin_workday"],
            "filled_admin_rest": result["filled_admin_rest"],
            "warnings": result["warnings"],
        },
        "people": people_summary,
    }
    return json.dumps(payload, ensure_ascii=False, indent=2)


def run_deepseek_check(result: dict[str, Any], config: dict[str, Any], reports_dir: Path) -> Path:
    """Run optional DeepSeek review and always write a Markdown report."""

    year = result["year"]
    month = result["month"]
    report_dir = reports_dir / f"{year}年{month:02d}月"
    report_dir.mkdir(parents=True, exist_ok=True)
    report_path = report_dir / f"{year}年{month}月DeepSeek_AI检查报告.md"

    ds_config = config.get("deepseek_check", {})
    enabled = bool(ds_config.get("enabled", False))
    api_key = deepseek_api_key(config)

    if not enabled or not api_key:
        reason = "配置未启用" if not enabled else "未填写 DeepSeek API Key"
        report_path.write_text(
            "# DeepSeek AI 检查报告\n\n"
            f"状态：已跳过\n\n原因：{reason}\n\n"
            "如需启用，请在 `attendance_config.json` 的 `deepseek_check` 中设置 "
            "`enabled: true`，并填写 `api_key`，或设置环境变量 `DEEPSEEK_API_KEY`。\n",
            encoding="utf-8",
        )
        return report_path

    base_url = str(ds_config.get("base_url", "https://api.deepseek.com")).rstrip("/")
    model = str(ds_config.get("model", "deepseek-v4-flash"))
    timeout = int(ds_config.get("timeout_seconds", 60))
    url = f"{base_url}/chat/completions"

    request_body = {
        "model": model,
        "messages": [
            {
                "role": "system",
                "content": (
                    "你是一个严谨的考勤复核助手。请根据用户提供的规则和统计数据，"
                    "检查是否存在明显异常。不要编造源数据中没有的信息。"
                ),
            },
            {
                "role": "user",
                "content": (
                    "请输出：1. 总体结论；2. 发现的问题；3. 建议人工复核点。\n\n"
                    + build_ai_check_payload(result)
                ),
            },
        ],
        "stream": False,
    }

    req = urllib.request.Request(
        url,
        data=json.dumps(request_body, ensure_ascii=False).encode("utf-8"),
        headers={
            "Content-Type": "application/json",
            "Authorization": f"Bearer {api_key}",
        },
        method="POST",
    )

    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            response_data = json.loads(resp.read().decode("utf-8"))
        content = response_data["choices"][0]["message"]["content"]
        report_path.write_text(
            "# DeepSeek AI 检查报告\n\n"
            f"状态：已完成\n\n模型：`{model}`\n\n"
            "注意：AI 检查只作为辅助，最终仍需人工确认。\n\n"
            "## 检查结果\n\n"
            f"{content}\n",
            encoding="utf-8",
        )
    except (urllib.error.URLError, urllib.error.HTTPError, KeyError, json.JSONDecodeError) as exc:
        report_path.write_text(
            "# DeepSeek AI 检查报告\n\n"
            "状态：调用失败\n\n"
            f"错误：{exc}\n\n"
            "本次考勤表和本地统计报告仍已生成；请人工复核或检查 API Key、网络和模型配置。\n",
            encoding="utf-8",
        )
    return report_path


def write_run_log(result: dict[str, Any], paths: dict[str, Path], logs_dir: Path) -> Path:
    """Write a JSON log for troubleshooting and future audits."""

    year = result["year"]
    month = result["month"]
    logs_dir.mkdir(parents=True, exist_ok=True)
    log_path = logs_dir / f"{year}年{month:02d}月运行日志.json"
    log_data = {
        "result": {
            key: value
            for key, value in result.items()
            if key not in {"person_daily_marks", "person_types"}
        },
        "paths": {key: str(value) for key, value in paths.items()},
    }
    log_path.write_text(json.dumps(log_data, ensure_ascii=False, indent=2), encoding="utf-8")
    return log_path


def print_result(result: dict[str, Any]) -> None:
    """Print a friendly summary for users who do not read JSON."""

    print("生成完成。")
    print(f"输出文件：{result['output']}")
    print(f"月份：{result['year']}年{result['month']}月")
    print(f"工作表：{result['sheet']}")
    print(f"写入区域：{result['date_range']}")
    print(f"班次格数：{result['filled_shift']}")
    print(f"备班格数：{result['filled_backup']}")
    print(f"休假格数：{result['filled_rest']}")
    print(f"行政班工作日格数：{result['filled_admin_workday']}")
    print(f"行政班休息日格数：{result['filled_admin_rest']}")
    print(f"自动修复模板外部公式：{result['fixed_external_formulas']} 处")
    if result.get("statistics_xlsx"):
        print(f"统计表：{result['statistics_xlsx']}")
    if result.get("ai_report"):
        print(f"AI检查报告：{result['ai_report']}")
    if result.get("run_log"):
        print(f"运行日志：{result['run_log']}")

    if result["warnings"]:
        print("\n注意事项：")
        for item in result["warnings"]:
            print(f"- {item}")

    print("\n请打开输出文件检查一遍，确认无误后再正式提交。")


def main() -> None:
    try:
        args = parse_args()
        base_dir = APP_DIR
        dirs = ensure_standard_dirs(base_dir)
        if not args.handover:
            args = prompt_for_missing_args(args, base_dir)

        handover_path = resolve_path(base_dir, args.handover, search_dirs=[dirs["handover"]])
        template_path = resolve_path(
            base_dir,
            args.template,
            DEFAULT_TEMPLATE,
            search_dirs=[dirs["templates"]],
        )
        config_path = resolve_path(base_dir, args.config, DEFAULT_CONFIG)
        if handover_path is None or template_path is None or config_path is None:
            raise ValueError("文件路径不能为空。")

        config = load_config(config_path)
        year, month = infer_year_month(handover_path, args.year, args.month)
        output_path = (
            resolve_path(base_dir, args.output)
            if args.output
            else default_output_path(template_path, year, month).resolve()
        )
        if output_path is None:
            raise ValueError("输出文件路径不能为空。")

        result = generate(handover_path, template_path, output_path, config, year, month)
        stats_xlsx, stats_csv = create_statistics_report(result, dirs["reports"])
        ai_report = run_deepseek_check(result, config, dirs["reports"])
        run_log = write_run_log(
            result,
            {
                "app_dir": base_dir,
                "handover": handover_path,
                "template": template_path,
                "config": config_path,
                "output": output_path,
                "statistics_xlsx": stats_xlsx,
                "statistics_csv": stats_csv,
                "ai_report": ai_report,
            },
            dirs["logs"],
        )
        result["statistics_xlsx"] = str(stats_xlsx)
        result["statistics_csv"] = str(stats_csv)
        result["ai_report"] = str(ai_report)
        result["run_log"] = str(run_log)
        print_result(result)
    except Exception as exc:
        print("\n生成失败：")
        print(exc)
        print("\n排查建议：")
        print("1. 确认交接班记录、模板、配置文件都在当前文件夹，或输入了完整路径。")
        print("2. 确认文件没有被 Excel/WPS 独占打开。")
        print("3. 确认交接班记录文件名里能看出年份和月份，例如：2026年6月交接班记录.xlsx。")
        print("4. 如果仍然失败，把上面的错误文字发给维护人员。")
        raise SystemExit(1)


if __name__ == "__main__":
    main()
