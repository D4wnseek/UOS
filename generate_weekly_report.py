# Copyright (c) lize@uniontech.com
# Weekly report generation script delivery for UnionTech.

from __future__ import annotations

import argparse
import datetime as dt
import math
import sys
from dataclasses import dataclass
from decimal import ROUND_HALF_UP, Decimal
from pathlib import Path
from typing import Dict, Iterable, List, Optional


SCRIPT_DIR = Path(__file__).resolve().parent
VENDOR_DIR = SCRIPT_DIR / ".vendor"
if VENDOR_DIR.exists():
    sys.path.insert(0, str(VENDOR_DIR))

import pandas as pd
import xlrd
import xlwt


PHONE_METRICS = ("接通量", "满意度", "参评率", "通话均长")
CHAT_METRICS = ("接入量", "有效对话数", "20s接通率")
PHONE_VERY_SATISFIED = "满意度评价=>非常满意"
PHONE_RATED_VALUES = {
    "满意度评价=>非常不满意",
    "满意度评价=>非常满意",
    "满意度评价=>满意",
    "满意度评价=>一般",
}

CELL_DASH = "——"
DATE_COL_START = 2
HEADER_FILL = 30  # light gray
DEFAULT_CSV_ENCODINGS = ("utf-8-sig", "utf-8", "gb18030", "gbk")


@dataclass
class TemplateGroup:
    agent: str
    rows: List[int]
    metrics: List[str]


@dataclass
class TemplateSection:
    title: str
    title_row: int
    header_row: int
    avg_col: int
    date_cols: List[int]
    groups: List[TemplateGroup]


def normalize_text(value: object) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and math.isnan(value):
        return ""
    return str(value).strip()


def to_excel_time_fraction(value: object) -> Optional[float]:
    if value is None:
        return None
    if isinstance(value, float) and math.isnan(value):
        return None
    if isinstance(value, pd.Timestamp):
        seconds = (
            value.hour * 3600
            + value.minute * 60
            + value.second
            + value.microsecond / 1_000_000
        )
        return seconds / 86400
    if isinstance(value, dt.datetime):
        seconds = (
            value.hour * 3600
            + value.minute * 60
            + value.second
            + value.microsecond / 1_000_000
        )
        return seconds / 86400
    if isinstance(value, dt.time):
        seconds = (
            value.hour * 3600
            + value.minute * 60
            + value.second
            + value.microsecond / 1_000_000
        )
        return seconds / 86400
    if isinstance(value, str):
        text = value.strip()
        if not text or text == "未排队":
            return None
        parts = text.split(":")
        if len(parts) == 3:
            hours, minutes, seconds = parts
            return (int(hours) * 3600 + int(minutes) * 60 + float(seconds)) / 86400
    return None


def to_date(value: object) -> Optional[dt.date]:
    if value is None:
        return None
    if isinstance(value, float) and math.isnan(value):
        return None
    if isinstance(value, pd.Timestamp):
        return value.date()
    if isinstance(value, dt.datetime):
        return value.date()
    if isinstance(value, dt.date):
        return value
    return pd.to_datetime(value).date()


def read_tabular_source(path: Path, *, nrows: Optional[int] = None) -> pd.DataFrame:
    suffix = path.suffix.lower()
    if suffix == ".csv":
        last_error: Optional[Exception] = None
        for encoding in DEFAULT_CSV_ENCODINGS:
            try:
                return pd.read_csv(path, encoding=encoding, nrows=nrows)
            except Exception as exc:
                last_error = exc
        raise last_error or RuntimeError(f"无法读取 CSV 文件: {path}")

    return pd.read_excel(path, sheet_name=0, nrows=nrows)


def get_column(df: pd.DataFrame, name: str) -> pd.Series:
    if name not in df.columns:
        raise KeyError(f"缺少字段: {name}")
    return df[name]


def load_phone_metrics(path: Path) -> Dict[str, Dict[dt.date, Dict[str, float]]]:
    df = read_tabular_source(path)
    df = df.copy()
    df["__date__"] = get_column(df, "时间").map(to_date)
    df["__agent__"] = get_column(df, "客服").map(normalize_text)
    df["__sat__"] = get_column(df, "满意度评价").map(normalize_text)
    df["__duration__"] = get_column(df, "通话时长").map(to_excel_time_fraction)
    df = df[(df["__date__"].notna()) & (df["__agent__"] != "")]

    grouped: Dict[str, Dict[dt.date, Dict[str, float]]] = {}
    for (agent, report_date), group in df.groupby(["__agent__", "__date__"], sort=False):
        total = len(group)
        very_satisfied = int((group["__sat__"] == PHONE_VERY_SATISFIED).sum())
        rated = int(group["__sat__"].isin(PHONE_RATED_VALUES).sum())
        avg_duration = float(group["__duration__"].dropna().mean()) if group["__duration__"].notna().any() else None

        grouped.setdefault(agent, {})[report_date] = {
            "接通量": float(total),
            "满意度": very_satisfied / total if total else None,
            "参评率": rated / total if total else None,
            "通话均长": avg_duration,
        }
    return grouped


def load_chat_metrics(path: Path) -> Dict[str, Dict[dt.date, Dict[str, float]]]:
    df = read_tabular_source(path)
    df = df.copy()
    df["__date__"] = get_column(df, "对话开始时间").map(to_date)
    df["__agent__"] = get_column(df, "客服").map(normalize_text)
    df["__customer_msgs__"] = pd.to_numeric(get_column(df, "对话客户消息数"), errors="coerce").fillna(0)
    df["__service_msgs__"] = pd.to_numeric(get_column(df, "客服消息数"), errors="coerce").fillna(0)
    df["__response__"] = get_column(df, "首次响应时间(时分秒)").map(to_excel_time_fraction)
    df = df[(df["__date__"].notna()) & (df["__agent__"] != "")]

    grouped: Dict[str, Dict[dt.date, Dict[str, float]]] = {}
    for (agent, report_date), group in df.groupby(["__agent__", "__date__"], sort=False):
        total = len(group)
        effective = int(
            ((group["__customer_msgs__"] >= 1) & (group["__service_msgs__"] >= 2)).sum()
        )
        avg_response = float(group["__response__"].dropna().mean()) if group["__response__"].notna().any() else None
        grouped.setdefault(agent, {})[report_date] = {
            "接入量": float(total),
            "有效对话数": float(effective),
            "20s接通率": avg_response,
        }
    return grouped


def collect_report_dates(*metric_maps: Dict[str, Dict[dt.date, Dict[str, float]]], max_days: int) -> List[dt.date]:
    dates = set()
    for metric_map in metric_maps:
        for day_map in metric_map.values():
            dates.update(day_map.keys())
    return sorted(dates)[-max_days:]


def detect_input_file(
    search_dirs: Iterable[Path],
    preferred_names: Iterable[str],
    expected_headers: Iterable[str],
) -> Path:
    preferred_names = list(preferred_names)
    expected_headers = set(expected_headers)

    for base_dir in search_dirs:
        for preferred_name in preferred_names:
            candidate = base_dir / preferred_name
            if candidate.exists():
                return candidate.resolve()

    for base_dir in search_dirs:
        candidates = []
        for pattern in ("*.xlsx", "*.xls", "*.csv"):
            candidates.extend(base_dir.glob(pattern))

        for candidate in sorted(candidates, key=lambda p: (p.suffix.lower(), p.name)):
            try:
                df = read_tabular_source(candidate, nrows=0)
                if expected_headers.issubset(set(map(str, df.columns))):
                    return candidate.resolve()
            except Exception:
                continue

    raise FileNotFoundError(f"未找到符合条件的输入文件: {', '.join(preferred_names)}")


def build_dynamic_template_sections(
    phone_agents: List[str],
    chat_agents: List[str],
    days: int,
) -> Dict[str, TemplateSection]:
    avg_col = DATE_COL_START + days
    date_cols = list(range(DATE_COL_START, avg_col))

    def build_section(
        title: str,
        title_row: int,
        metrics: Iterable[str],
        agents: Iterable[str],
    ) -> TemplateSection:
        metrics_list = list(metrics)
        header_row = title_row + 1
        next_row = header_row + 1
        groups: List[TemplateGroup] = []

        for agent in agents:
            rows = list(range(next_row, next_row + len(metrics_list)))
            groups.append(TemplateGroup(agent=agent, rows=rows, metrics=metrics_list[:]))
            next_row += len(metrics_list)

        return TemplateSection(
            title=title,
            title_row=title_row,
            header_row=header_row,
            avg_col=avg_col,
            date_cols=date_cols[:],
            groups=groups,
        )

    phone_section = build_section("电话", 1, PHONE_METRICS, phone_agents)
    next_title_row = (
        phone_section.groups[-1].rows[-1] + 1
        if phone_section.groups
        else phone_section.header_row + 1
    )
    chat_section = build_section("在线", next_title_row, CHAT_METRICS, chat_agents)
    return {"电话": phone_section, "在线": chat_section}


def parse_template_sections(template_path: Path) -> Dict[str, TemplateSection]:
    wb = xlrd.open_workbook(template_path)
    ws = wb.sheet_by_index(0)
    rows = [normalize_text(ws.cell_value(r, 0)) for r in range(ws.nrows)]
    section_titles = {"电话", "在线"}
    sections: Dict[str, TemplateSection] = {}

    for row_idx, title in enumerate(rows):
        if title not in section_titles:
            continue

        next_title_row = ws.nrows
        for probe in range(row_idx + 1, ws.nrows):
            if rows[probe] in section_titles:
                next_title_row = probe
                break

        header_row = row_idx + 1
        avg_col = next(
            c
            for c in range(ws.ncols)
            if normalize_text(ws.cell_value(header_row, c)) == "日均"
        )
        date_cols = list(range(DATE_COL_START, avg_col))

        groups: List[TemplateGroup] = []
        current_agent = ""
        current_rows: List[int] = []
        current_metrics: List[str] = []
        for data_row in range(header_row + 1, next_title_row):
            metric = normalize_text(ws.cell_value(data_row, 1))
            if not metric:
                continue

            agent = normalize_text(ws.cell_value(data_row, 0))
            if agent:
                if current_agent:
                    groups.append(
                        TemplateGroup(
                            agent=current_agent,
                            rows=current_rows,
                            metrics=current_metrics,
                        )
                    )
                current_agent = agent
                current_rows = []
                current_metrics = []

            current_rows.append(data_row)
            current_metrics.append(metric)

        if current_agent:
            groups.append(
                TemplateGroup(
                    agent=current_agent,
                    rows=current_rows,
                    metrics=current_metrics,
                )
            )

        sections[title] = TemplateSection(
            title=title,
            title_row=row_idx,
            header_row=header_row,
            avg_col=avg_col,
            date_cols=date_cols,
            groups=groups,
        )

    missing = {"电话", "在线"} - set(sections)
    if missing:
        raise ValueError(f"模板里缺少区块: {', '.join(sorted(missing))}")
    return sections


def select_average_positions(daily_values: List[Optional[float]]) -> List[int]:
    return [idx for idx, value in enumerate(daily_values) if value is not None]


def compute_average(values: List[Optional[float]], positions: Iterable[int]) -> Optional[float]:
    selected = [values[idx] for idx in positions if values[idx] is not None]
    if not selected:
        return None
    return float(sum(selected) / len(selected))


def round_half_up_int(value: float) -> int:
    return int(Decimal(str(value)).quantize(Decimal("1"), rounding=ROUND_HALF_UP))


def build_styles() -> Dict[str, xlwt.XFStyle]:
    def make_style(
        *,
        num_format: Optional[str] = None,
        fill: bool = False,
        border: bool = True,
        bold: bool = False,
    ) -> xlwt.XFStyle:
        style = xlwt.XFStyle()

        font = xlwt.Font()
        font.bold = bold
        style.font = font

        alignment = xlwt.Alignment()
        alignment.horz = xlwt.Alignment.HORZ_CENTER
        alignment.vert = xlwt.Alignment.VERT_CENTER
        style.alignment = alignment

        if border:
            borders = xlwt.Borders()
            borders.left = xlwt.Borders.THIN
            borders.right = xlwt.Borders.THIN
            borders.top = xlwt.Borders.THIN
            borders.bottom = xlwt.Borders.THIN
            style.borders = borders

        if fill:
            pattern = xlwt.Pattern()
            pattern.pattern = xlwt.Pattern.SOLID_PATTERN
            pattern.pattern_fore_colour = HEADER_FILL
            style.pattern = pattern

        if num_format:
            style.num_format_str = num_format
        return style

    return {
        "blank": make_style(border=False),
        "section": make_style(bold=True),
        "header_text": make_style(fill=True, bold=True),
        "header_date": make_style(num_format="yyyy/m/d", fill=True, bold=True),
        "text": make_style(),
        "count": make_style(),
        "count_avg": make_style(num_format="0"),
        "percent": make_style(num_format="0%"),
        "time": make_style(num_format="h:mm:ss"),
    }


def write_cell(
    sheet: xlwt.Worksheet,
    row: int,
    col: int,
    value: object,
    *,
    style: xlwt.XFStyle,
) -> None:
    sheet.write(row, col, value, style)


def render_report(
    template_sections: Dict[str, TemplateSection],
    dates: List[dt.date],
    phone_metrics: Dict[str, Dict[dt.date, Dict[str, float]]],
    chat_metrics: Dict[str, Dict[dt.date, Dict[str, float]]],
    output_path: Path,
) -> None:
    workbook = xlwt.Workbook(encoding="utf-8")
    sheet = workbook.add_sheet("Sheet1")
    styles = build_styles()

    total_cols = max(section.avg_col for section in template_sections.values()) + 1
    max_row = 0
    for section in template_sections.values():
        max_row = max(max_row, section.header_row)
        for group in section.groups:
            max_row = max(max_row, group.rows[-1])

    for col in range(total_cols):
        sheet.col(col).width = 3168
    for row in range(max_row + 1):
        sheet.row(row).height = 480

    for section_title, section in template_sections.items():
        sheet.write_merge(
            section.title_row,
            section.title_row,
            0,
            total_cols - 1,
            section_title,
            styles["section"],
        )

        write_cell(sheet, section.header_row, 0, "姓名", style=styles["header_text"])
        write_cell(sheet, section.header_row, 1, "指标/日期", style=styles["header_text"])

        padded_dates: List[Optional[dt.date]] = dates[: len(section.date_cols)]
        padded_dates.extend([None] * (len(section.date_cols) - len(padded_dates)))
        for date_col, value in zip(section.date_cols, padded_dates):
            if value is None:
                write_cell(sheet, section.header_row, date_col, "", style=styles["header_text"])
            else:
                write_cell(
                    sheet,
                    section.header_row,
                    date_col,
                    dt.datetime.combine(value, dt.time()),
                    style=styles["header_date"],
                )
        write_cell(sheet, section.header_row, section.avg_col, "日均", style=styles["header_text"])

        source_metrics = phone_metrics if section_title == "电话" else chat_metrics
        time_metrics = {"通话均长", "20s接通率"}
        percent_metrics = {"满意度", "参评率"}

        for group in section.groups:
            first_row = group.rows[0]
            last_row = group.rows[-1]
            sheet.write_merge(first_row, last_row, 0, 0, group.agent, styles["text"])

            for row_idx, metric in zip(group.rows, group.metrics):
                write_cell(sheet, row_idx, 1, metric, style=styles["text"])

                day_values: List[Optional[float]] = []
                for date_col, report_date in zip(section.date_cols, padded_dates):
                    value = None
                    if report_date is not None:
                        value = source_metrics.get(group.agent, {}).get(report_date, {}).get(metric)
                    day_values.append(value)

                    if value is None:
                        write_cell(sheet, row_idx, date_col, CELL_DASH, style=styles["text"])
                    elif metric in time_metrics:
                        write_cell(sheet, row_idx, date_col, value, style=styles["time"])
                    elif metric in percent_metrics:
                        write_cell(sheet, row_idx, date_col, value, style=styles["percent"])
                    else:
                        write_cell(sheet, row_idx, date_col, value, style=styles["count"])

                positions = select_average_positions(day_values)
                avg_value = compute_average(day_values, positions)
                if avg_value is None:
                    write_cell(sheet, row_idx, section.avg_col, CELL_DASH, style=styles["text"])
                elif metric in time_metrics:
                    write_cell(sheet, row_idx, section.avg_col, avg_value, style=styles["time"])
                elif metric in percent_metrics:
                    write_cell(sheet, row_idx, section.avg_col, avg_value, style=styles["percent"])
                else:
                    write_cell(
                        sheet,
                        row_idx,
                        section.avg_col,
                        round_half_up_int(avg_value),
                        style=styles["count_avg"],
                    )

    workbook.save(str(output_path))


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="根据电话和在线原始数据生成周报汇总.xls"
    )
    parser.add_argument("--chat", help="即时聊天对话记录.xlsx")
    parser.add_argument("--phone", help="通话记录--数据源.xlsx")
    parser.add_argument(
        "--template",
        help="可选。若传入周报汇总.xls，则按文件版式解析；不传则根据原始数据动态生成版式。",
    )
    parser.add_argument(
        "--output",
        default=str(SCRIPT_DIR / "周报汇总-生成.xls"),
        help="输出文件路径，默认写到脚本目录下的 周报汇总-生成.xls",
    )
    parser.add_argument(
        "--days",
        type=int,
        default=7,
        help="取最近多少个日期列，默认 7",
    )
    return parser


def main() -> int:
    parser = build_parser()
    args = parser.parse_args()

    search_dirs = [Path.cwd().resolve()]
    if SCRIPT_DIR.resolve() not in search_dirs:
        search_dirs.append(SCRIPT_DIR.resolve())

    chat_path = (
        Path(args.chat).expanduser().resolve()
        if args.chat
        else detect_input_file(
            search_dirs,
            ("即时聊天对话记录.xlsx",),
            ("客服", "对话开始时间", "对话客户消息数", "客服消息数", "首次响应时间(时分秒)"),
        )
    )
    phone_path = (
        Path(args.phone).expanduser().resolve()
        if args.phone
        else detect_input_file(
            search_dirs,
            ("通话记录--数据源.xlsx",),
            ("时间", "客服", "满意度评价", "通话时长"),
        )
    )
    output_path = Path(args.output).expanduser().resolve()
    template_path = Path(args.template).expanduser().resolve() if args.template else None

    phone_metrics = load_phone_metrics(phone_path)
    chat_metrics = load_chat_metrics(chat_path)
    report_dates = collect_report_dates(phone_metrics, chat_metrics, max_days=args.days)
    template_sections = (
        parse_template_sections(template_path)
        if template_path
        else build_dynamic_template_sections(
            phone_agents=list(phone_metrics.keys()),
            chat_agents=list(chat_metrics.keys()),
            days=args.days,
        )
    )
    render_report(
        template_sections=template_sections,
        dates=report_dates,
        phone_metrics=phone_metrics,
        chat_metrics=chat_metrics,
        output_path=output_path,
    )

    print(f"已生成: {output_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
