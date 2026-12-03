from __future__ import annotations

from datetime import datetime
from io import BytesIO
from pathlib import Path
from typing import Any, Iterable, Sequence

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
import pandas as pd
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


REQUIRED_COLUMNS = ["일자", "생산라인", "품목", "계획수량", "생산수량", "불량수량", "정지시간(분)"]
NUMERIC_COLUMNS = ["계획수량", "생산수량", "불량수량", "정지시간(분)"]
COLUMN_ALIASES = {
    "일자": ["일자", "날짜", "생산일자", "생산일", "date"],
    "생산라인": ["생산라인", "라인", "라인명", "생산 라인", "production line"],
    "품목": ["품목", "제품", "제품명", "품명", "item", "product"],
    "계획수량": ["계획수량", "생산계획", "계획", "계획량", "planned quantity"],
    "생산수량": ["생산수량", "실적수량", "실제생산수량", "생산실적", "actual quantity"],
    "불량수량": ["불량수량", "불량", "불량품수량", "defect quantity"],
    "정지시간(분)": ["정지시간(분)", "정지시간", "설비정지시간", "비가동시간(분)", "downtime (min)"],
}
DISPLAY_NAMES = {
    "계획수량": "계획 생산수량",
    "생산수량": "실제 생산수량",
    "불량수량": "불량수량",
    "정지시간(분)": "정지시간(분)",
}


class DataLoadError(ValueError):
    """Raised when no input file can be used for analysis."""


def _column_key(value: Any) -> str:
    return "".join(str(value).strip().lower().split())


def normalize_columns(frame: pd.DataFrame) -> pd.DataFrame:
    lookup = {_column_key(alias): canonical for canonical, aliases in COLUMN_ALIASES.items() for alias in aliases}
    rename = {column: lookup[_column_key(column)] for column in frame.columns if _column_key(column) in lookup}
    return frame.rename(columns=rename)


def _issue(source: str, row: int | str, field: str, message: str, severity: str = "오류") -> dict[str, Any]:
    return {"파일": source, "행": row, "항목": field, "내용": message, "구분": severity}


def load_sources(sources: Iterable[tuple[str, bytes]]) -> tuple[pd.DataFrame, pd.DataFrame, list[str]]:
    """Read, normalize, validate, and combine uploaded Excel files."""
    valid_frames: list[pd.DataFrame] = []
    issues: list[dict[str, Any]] = []
    loaded_names: list[str] = []

    for source_name, payload in sources:
        try:
            frame = pd.read_excel(BytesIO(payload), sheet_name=0)
        except Exception as exc:
            issues.append(_issue(source_name, "-", "파일", f"엑셀 파일을 읽지 못했습니다: {exc}"))
            continue

        frame = normalize_columns(frame)
        repeated_required = [column for column in REQUIRED_COLUMNS if list(frame.columns).count(column) > 1]
        if repeated_required:
            issues.append(_issue(source_name, "-", "필수 열", f"같은 필수 항목에 대응하는 열이 중복되었습니다: {', '.join(repeated_required)}"))
            continue
        missing_columns = [column for column in REQUIRED_COLUMNS if column not in frame.columns]
        if missing_columns:
            issues.append(_issue(source_name, "-", "필수 열", f"누락된 열: {', '.join(missing_columns)}"))
            continue

        frame = frame[REQUIRED_COLUMNS].copy()
        frame["__source"] = source_name
        frame["__row"] = range(2, len(frame) + 2)
        loaded_names.append(source_name)
        valid_frames.append(frame)

    if not valid_frames:
        details = "; ".join(f"{item['파일']}: {item['내용']}" for item in issues)
        raise DataLoadError(details or "분석할 수 있는 엑셀 파일이 없습니다.")

    combined = pd.concat(valid_frames, ignore_index=True)
    for column in NUMERIC_COLUMNS:
        original = combined[column]
        converted = pd.to_numeric(original, errors="coerce")
        for idx in combined.index[converted.isna()]:
            value = original.loc[idx]
            row_label = combined.at[idx, "__row"]
            message = "값이 비어 있습니다." if pd.isna(value) else f"숫자로 변환할 수 없습니다: {value}"
            issues.append(_issue(combined.at[idx, "__source"], row_label, column, message))
        combined[column] = converted

    parsed_dates = pd.to_datetime(combined["일자"], errors="coerce")
    for idx in combined.index[parsed_dates.isna()]:
        value = combined.at[idx, "일자"]
        message = "값이 비어 있습니다." if pd.isna(value) else f"날짜로 변환할 수 없습니다: {value}"
        issues.append(_issue(combined.at[idx, "__source"], combined.at[idx, "__row"], "일자", message))
    combined["일자"] = parsed_dates

    for column in ["생산라인", "품목"]:
        blank = combined[column].isna() | combined[column].astype(str).str.strip().eq("")
        for idx in combined.index[blank]:
            issues.append(_issue(combined.at[idx, "__source"], combined.at[idx, "__row"], column, "값이 비어 있습니다."))
        combined[column] = combined[column].astype("string").str.strip()

    invalid = combined[NUMERIC_COLUMNS].isna().any(axis=1) | combined["일자"].isna()
    invalid |= combined["생산라인"].isna() | combined["품목"].isna()
    negative = combined[NUMERIC_COLUMNS].lt(0).any(axis=1)
    for idx in combined.index[negative]:
        issues.append(_issue(combined.at[idx, "__source"], combined.at[idx, "__row"], "수량/시간", "음수 수량 또는 정지시간은 허용되지 않습니다."))
    invalid |= negative

    excess_defects = combined["불량수량"] > combined["생산수량"]
    for idx in combined.index[excess_defects]:
        issues.append(_issue(combined.at[idx, "__source"], combined.at[idx, "__row"], "불량수량", "불량수량이 생산수량보다 많습니다."))
    invalid |= excess_defects

    clean = combined.loc[~invalid, REQUIRED_COLUMNS + ["__source", "__row"]].copy()
    duplicate_mask = clean.duplicated(subset=REQUIRED_COLUMNS, keep="first")
    for idx in clean.index[duplicate_mask]:
        issues.append(_issue(clean.at[idx, "__source"], clean.at[idx, "__row"], "중복", "동일한 생산실적 행을 중복 제거했습니다.", "주의"))
    clean = clean.loc[~duplicate_mask].reset_index(drop=True)
    clean["일자"] = pd.to_datetime(clean["일자"])
    clean["양품수량"] = clean["생산수량"] - clean["불량수량"]

    issue_frame = pd.DataFrame(issues, columns=["파일", "행", "항목", "내용", "구분"])
    return clean, issue_frame, loaded_names


def ratio(numerator: float, denominator: float) -> float:
    return float(numerator / denominator * 100) if denominator else 0.0


def filter_data(
    frame: pd.DataFrame,
    start_date: Any,
    end_date: Any,
    selected_lines: Sequence[str] = (),
    selected_products: Sequence[str] = (),
) -> pd.DataFrame:
    filtered = frame.loc[frame["일자"].dt.date.between(start_date, end_date)]
    if selected_lines and "전체" not in selected_lines:
        filtered = filtered.loc[filtered["생산라인"].isin(selected_lines)]
    if selected_products and "전체" not in selected_products:
        filtered = filtered.loc[filtered["품목"].isin(selected_products)]
    return filtered.copy()


def _aggregate(frame: pd.DataFrame, key: str) -> pd.DataFrame:
    if frame.empty:
        return pd.DataFrame(columns=[key, "계획수량", "생산수량", "불량수량", "양품수량", "정지시간(분)", "달성률(%)", "불량률(%)"])
    grouped = frame.groupby(key, dropna=False, as_index=False).agg(
        계획수량=("계획수량", "sum"),
        생산수량=("생산수량", "sum"),
        불량수량=("불량수량", "sum"),
        양품수량=("양품수량", "sum"),
        **{"정지시간(분)": ("정지시간(분)", "sum")},
    )
    grouped["달성률(%)"] = grouped.apply(lambda row: ratio(row["생산수량"], row["계획수량"]), axis=1)
    grouped["불량률(%)"] = grouped.apply(lambda row: ratio(row["불량수량"], row["생산수량"]), axis=1)
    return grouped


def analyze(
    frame: pd.DataFrame,
    target_attainment: float = 100.0,
    allowed_defect_rate: float = 2.0,
) -> dict[str, Any]:
    """Build all report metrics from the same currently filtered rows."""
    data = frame.copy()
    totals = {column: float(data[column].sum()) for column in NUMERIC_COLUMNS}
    totals["양품수량"] = totals["생산수량"] - totals["불량수량"]
    totals["달성률(%)"] = ratio(totals["생산수량"], totals["계획수량"])
    totals["불량률(%)"] = ratio(totals["불량수량"], totals["생산수량"])
    lines = _aggregate(data, "생산라인").sort_values("생산수량", ascending=False, ignore_index=True)
    products = _aggregate(data, "품목").sort_values("생산수량", ascending=False, ignore_index=True)
    daily = _aggregate(data.assign(일자=data["일자"].dt.date), "일자").sort_values("일자", ignore_index=True)
    below_target = lines.loc[lines["달성률(%)"] < target_attainment].copy()
    above_defect = lines.loc[lines["불량률(%)"] > allowed_defect_rate].copy()
    below_target_products = products.loc[products["달성률(%)"] < target_attainment].copy()
    above_defect_products = products.loc[products["불량률(%)"] > allowed_defect_rate].copy()
    return {
        "data": data,
        "totals": totals,
        "lines": lines,
        "products": products,
        "daily": daily,
        "target_attainment": float(target_attainment),
        "allowed_defect_rate": float(allowed_defect_rate),
        "below_target": below_target,
        "above_defect": above_defect,
        "below_target_products": below_target_products,
        "above_defect_products": above_defect_products,
    }


def make_opinions(analysis: dict[str, Any], issue_frame: pd.DataFrame | None = None) -> dict[str, list[str]]:
    totals = analysis["totals"]
    lines = analysis["lines"]
    target = analysis["target_attainment"]
    defect_limit = analysis["allowed_defect_rate"]
    summary = [
        f"분석 대상의 계획 {totals['계획수량']:,.0f}개 중 실제 {totals['생산수량']:,.0f}개를 생산해 달성률은 {totals['달성률(%)']:.1f}%입니다.",
        f"양품은 {totals['양품수량']:,.0f}개이며, 전체 불량률은 {totals['불량률(%)']:.2f}%입니다.",
        f"설비 정지시간은 총 {totals['정지시간(분)']:,.0f}분입니다.",
    ]
    concerns: list[str] = []
    actions: list[str] = []
    if totals["달성률(%)"] >= target:
        concerns.append(f"전체 생산 달성률이 목표 기준 {target:.1f}% 이상입니다.")
    else:
        concerns.append(f"전체 생산 달성률 {totals['달성률(%)']:.1f}%가 목표 기준 {target:.1f}%에 미달합니다.")
        actions.append("계획 대비 실적 미달 날짜·라인·품목과 작업계획 변경 이력을 대조해 생산 차질 구간을 확인합니다.")
    if totals["불량률(%)"] > defect_limit:
        concerns.append(f"전체 불량률 {totals['불량률(%)']:.2f}%가 허용 기준 {defect_limit:.2f}%를 초과합니다.")
        actions.append("불량 유형 및 발생 공정 데이터를 확인하고, 원인 확인 전에는 특정 원인으로 단정하지 않습니다.")
    else:
        concerns.append(f"전체 불량률이 허용 기준 {defect_limit:.2f}% 이내입니다.")

    if not lines.empty:
        qualified = lines.loc[(lines["달성률(%)"] >= target) & (lines["불량률(%)"] <= defect_limit)]
        if not qualified.empty:
            best = qualified.sort_values(["달성률(%)", "생산수량"], ascending=False).iloc[0]
            concerns.append(f"기준을 모두 충족한 우수 라인은 {best['생산라인']} (달성률 {best['달성률(%)']:.1f}%, 불량률 {best['불량률(%)']:.2f}%)입니다.")
        elif lines["생산수량"].sum() > 0:
            best = lines.sort_values(["달성률(%)", "생산수량"], ascending=False).iloc[0]
            concerns.append(f"생산 달성률이 가장 높은 라인은 {best['생산라인']} ({best['달성률(%)']:.1f}%)입니다. 두 기준을 모두 충족한 라인은 없습니다.")
        for _, row in analysis["below_target"].iterrows():
            concerns.append(f"목표 달성률 미달 라인: {row['생산라인']} ({row['달성률(%)']:.1f}%).")
        for _, row in analysis["above_defect"].iterrows():
            concerns.append(f"불량률 초과 라인: {row['생산라인']} ({row['불량률(%)']:.2f}%).")
        if analysis["below_target"].empty and analysis["above_defect"].empty:
            concerns.append("설정한 기준을 초과하거나 미달한 생산라인이 없습니다.")
    if totals["정지시간(분)"] > 0:
        line_stops = lines.sort_values("정지시간(분)", ascending=False)
        if not line_stops.empty:
            concerns.append(f"정지시간이 가장 긴 라인은 {line_stops.iloc[0]['생산라인']} ({line_stops.iloc[0]['정지시간(분)']:,.0f}분)입니다.")
            actions.append("정지시간 상위 라인의 정지 발생 시각·설비·정지 사유 기록을 확인해 재발 방지 과제를 선정합니다.")
    if issue_frame is not None and not issue_frame.empty:
        concerns.append(f"데이터 검증에서 {len(issue_frame)}건의 오류·주의 항목이 확인되어 상세 내용을 확인해야 합니다.")
        actions.append("검증 오류가 있는 행은 분석에서 제외했으며, 원본 파일을 정정한 후 다시 분석합니다.")
    if not actions:
        actions.append("현재 기준을 유지하면서 일자별 생산·불량·정지시간 추이를 정기적으로 점검합니다.")
    actions.append("현 데이터에 없는 원인 정보는 추정하지 말고, 현장 확인과 작업 기록을 통해 추가 검증합니다.")
    return {"summary": summary, "concerns": concerns, "actions": actions}


def _table_workbook_sheet(ws: Any, title: str, frame: pd.DataFrame, percent_columns: Sequence[str] = ()) -> None:
    ws.append([title])
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max(1, len(frame.columns)))
    ws["A1"].font = Font(name="맑은 고딕", size=16, bold=True, color="FFFFFF")
    ws["A1"].fill = PatternFill("solid", fgColor="17365D")
    ws["A1"].alignment = Alignment(vertical="center")
    ws.row_dimensions[1].height = 30
    if frame.empty:
        ws.append(["해당 데이터 없음"])
        return
    ws.append(list(frame.columns))
    for cell in ws[2]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="4472C4")
        cell.alignment = Alignment(horizontal="center", wrap_text=True)
    for row in frame.itertuples(index=False, name=None):
        ws.append([value.to_pydatetime() if isinstance(value, pd.Timestamp) else value for value in row])
    ws.freeze_panes = "A3"
    ws.auto_filter.ref = ws.dimensions
    for column_index, column_name in enumerate(frame.columns, 1):
        max_len = max(len(str(column_name)), *(len(str(ws.cell(row, column_index).value or "")) for row in range(3, ws.max_row + 1)))
        ws.column_dimensions[get_column_letter(column_index)].width = min(max(max_len + 2, 12), 30)
        if column_name in percent_columns:
            for row in range(3, ws.max_row + 1):
                ws.cell(row, column_index).number_format = "0.00"
        elif column_name in NUMERIC_COLUMNS + ["양품수량", "계획수량", "생산수량", "불량수량"]:
            for row in range(3, ws.max_row + 1):
                ws.cell(row, column_index).number_format = "#,##0.##"
    for row in ws.iter_rows(min_row=3):
        for cell in row:
            cell.border = Border(bottom=Side(style="hair", color="D9E2F3"))


def build_excel(analysis: dict[str, Any], issue_frame: pd.DataFrame | None = None) -> bytes:
    workbook = Workbook()
    summary = workbook.active
    summary.title = "종합 요약"
    summary_rows = [
        ["분석 시작일", analysis["data"]["일자"].min().date().isoformat() if not analysis["data"].empty else "-"],
        ["분석 종료일", analysis["data"]["일자"].max().date().isoformat() if not analysis["data"].empty else "-"],
        ["계획 생산수량", analysis["totals"]["계획수량"]],
        ["실제 생산수량", analysis["totals"]["생산수량"]],
        ["생산 달성률(%)", analysis["totals"]["달성률(%)"]],
        ["불량수량", analysis["totals"]["불량수량"]],
        ["불량률(%)", analysis["totals"]["불량률(%)"]],
        ["양품수량", analysis["totals"]["양품수량"]],
        ["누적 설비 정지시간(분)", analysis["totals"]["정지시간(분)"]],
        ["목표 달성률 기준(%)", analysis["target_attainment"]],
        ["허용 불량률 기준(%)", analysis["allowed_defect_rate"]],
    ]
    summary.append(["생산실적 분석 요약"])
    summary.merge_cells("A1:B1")
    summary["A1"].font = Font(size=16, bold=True, color="FFFFFF")
    summary["A1"].fill = PatternFill("solid", fgColor="17365D")
    summary["A1"].alignment = Alignment(vertical="center")
    summary.row_dimensions[1].height = 30
    summary.append(["항목", "값"])
    for row in summary_rows:
        summary.append(row)
    for cell in summary[2]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="4472C4")
    summary.column_dimensions["A"].width = 28
    summary.column_dimensions["B"].width = 24
    for row in range(3, summary.max_row + 1):
        if "%" in str(summary.cell(row, 1).value):
            summary.cell(row, 2).number_format = "0.00"
        elif isinstance(summary.cell(row, 2).value, (int, float)):
            summary.cell(row, 2).number_format = "#,##0.##"

    raw_export = analysis["data"].drop(columns=["__source", "__row"], errors="ignore")
    sheets = [
        ("통합 생산실적", raw_export, ()),
        ("생산라인별 분석", analysis["lines"], ("달성률(%)", "불량률(%)")),
        ("제품별 분석", analysis["products"], ("달성률(%)", "불량률(%)")),
        ("날짜별 분석", analysis["daily"], ("달성률(%)", "불량률(%)")),
        ("이상 항목 및 데이터 검증 결과", issue_frame if issue_frame is not None else pd.DataFrame(columns=["파일", "행", "항목", "내용", "구분"]), ()),
    ]
    for sheet_name, frame, percentages in sheets:
        ws = workbook.create_sheet(sheet_name)
        _table_workbook_sheet(ws, sheet_name, frame, percentages)
        for row_idx in range(3, ws.max_row + 1):
            line_column = frame.columns.get_loc("생산라인") + 1 if "생산라인" in frame.columns else None
            product_column = frame.columns.get_loc("품목") + 1 if "품목" in frame.columns else None
            if line_column and ws.cell(row_idx, line_column).value in set(analysis["below_target"]["생산라인"]):
                ws.cell(row_idx, line_column).fill = PatternFill("solid", fgColor="FFF2CC")
            if line_column and ws.cell(row_idx, line_column).value in set(analysis["above_defect"]["생산라인"]):
                ws.cell(row_idx, line_column).fill = PatternFill("solid", fgColor="F4CCCC")
            if product_column and ws.cell(row_idx, product_column).value in set(analysis["below_target_products"]["품목"]):
                ws.cell(row_idx, product_column).fill = PatternFill("solid", fgColor="FFF2CC")
            if product_column and ws.cell(row_idx, product_column).value in set(analysis["above_defect_products"]["품목"]):
                ws.cell(row_idx, product_column).fill = PatternFill("solid", fgColor="F4CCCC")
    output = BytesIO()
    workbook.save(output)
    return output.getvalue()


def _replace_paragraph_marker(paragraph: Any, marker: str, replacement: str) -> None:
    if marker not in paragraph.text:
        return
    for run in paragraph.runs:
        if marker in run.text:
            run.text = run.text.replace(marker, replacement)
            return
    paragraph.text = paragraph.text.replace(marker, replacement)


def _add_table_after(document: Document, paragraph: Any, frame: pd.DataFrame, max_rows: int = 30) -> None:
    if frame.empty:
        paragraph.insert_paragraph_before("해당 조건에 해당하는 데이터가 없습니다.")
        return
    table = document.add_table(rows=1, cols=len(frame.columns))
    table.style = "Light Shading Accent 1"
    for cell, label in zip(table.rows[0].cells, frame.columns):
        cell.text = str(label)
    for values in frame.head(max_rows).itertuples(index=False, name=None):
        cells = table.add_row().cells
        for cell, value in zip(cells, values):
            cell.text = f"{value:,.2f}" if isinstance(value, float) else str(value)
    paragraph._p.addnext(table._tbl)


def _add_images_after(document: Document, paragraph: Any, images: Sequence[BytesIO]) -> None:
    anchor = paragraph._p
    for image in images:
        image_paragraph = document.add_paragraph()
        image_paragraph.add_run().add_picture(image, width=Inches(6.2))
        anchor.addnext(image_paragraph._p)
        anchor = image_paragraph._p


def _chart_images(analysis: dict[str, Any]) -> list[BytesIO]:
    images: list[BytesIO] = []
    plt.rcParams["font.family"] = ["Malgun Gothic", "DejaVu Sans"]
    plt.rcParams["axes.unicode_minus"] = False
    datasets = [
        (analysis["daily"], "일자", ["계획수량", "생산수량"], "일자별 계획 대비 생산 실적"),
        (analysis["lines"], "생산라인", ["달성률(%)"], "생산라인별 생산 달성률"),
    ]
    for frame, x_col, y_cols, title in datasets:
        if frame.empty:
            continue
        fig, axis = plt.subplots(figsize=(8, 3.8))
        plot_data = frame.tail(20) if x_col == "일자" else frame
        for column in y_cols:
            axis.plot(plot_data[x_col].astype(str), plot_data[column], marker="o", label=column)
        axis.set_title(title)
        axis.tick_params(axis="x", labelrotation=35)
        axis.legend()
        fig.tight_layout()
        image = BytesIO()
        fig.savefig(image, format="png", dpi=150)
        plt.close(fig)
        image.seek(0)
        images.append(image)
    return images


def build_word(
    analysis: dict[str, Any],
    issue_frame: pd.DataFrame | None = None,
    template_path: Path | None = None,
) -> bytes:
    if template_path is not None and template_path.exists():
        document = Document(str(template_path))
    else:
        document = Document()
        document.add_heading("1. 생산실적 분석 보고서", 0)
        document.add_paragraph("2. 작성일 및 분석 대상 기간: {{REPORT_DATE}} | {{PERIOD}}")
        for heading, marker in [
            ("3. 분석 개요", "{{OVERVIEW}}"),
            ("4. 종합 생산실적", "{{KPI}}"),
            ("5. 주요 KPI 요약", "{{KPI_TABLE}}"),
            ("", "{{CHARTS}}"),
            ("6. 생산라인별 실적 분석", "{{LINES}}"),
            ("7. 제품별 실적 분석", "{{PRODUCTS}}"),
            ("8. 주요 문제점 및 확인 사항", "{{CONCERNS}}"),
            ("9. 종합 분석 의견", "{{OPINION}}"),
            ("10. 개선방안 및 후속 조치", "{{ACTIONS}}"),
        ]:
            if heading:
                document.add_heading(heading, level=1)
            document.add_paragraph(marker)

    data = analysis["data"]
    start = data["일자"].min().date().isoformat() if not data.empty else "-"
    end = data["일자"].max().date().isoformat() if not data.empty else "-"
    totals = analysis["totals"]
    opinions = make_opinions(analysis, issue_frame)
    markers = {
        "{{REPORT_DATE}}": datetime.now().strftime("%Y-%m-%d"),
        "{{PERIOD}}": f"{start} ~ {end}",
        "{{OVERVIEW}}": f"작성일: {datetime.now():%Y-%m-%d} | 분석 대상 기간: {start} ~ {end} | 분석 데이터: {len(data):,}행",
        "{{KPI}}": (
            f"계획 {totals['계획수량']:,.0f}개 / 생산 {totals['생산수량']:,.0f}개 / 달성률 {totals['달성률(%)']:.2f}% / "
            f"불량 {totals['불량수량']:,.0f}개 ({totals['불량률(%)']:.2f}%) / 양품 {totals['양품수량']:,.0f}개 / "
            f"정지시간 {totals['정지시간(분)']:,.0f}분"
        ),
        "{{CONCERNS}}": "\n".join(f"• {item}" for item in opinions["concerns"]),
        "{{OPINION}}": "\n".join(opinions["summary"]),
        "{{ACTIONS}}": "\n".join(f"• {item}" for item in opinions["actions"]),
        "{{LINES}}": "생산라인별 계획·실적·달성률·불량률 및 정지시간 분석입니다.",
        "{{PRODUCTS}}": "제품별 계획·실적·달성률·불량률 분석입니다.",
        "{{KPI_TABLE}}": "",
        "{{CHARTS}}": "",
    }
    all_paragraphs = list(document.paragraphs)
    for table in document.tables:
        for row in table.rows:
            all_paragraphs.extend(cell for cell in row.cells for cell in cell.paragraphs)
    line_marker_paragraphs = [paragraph for paragraph in all_paragraphs if "{{LINES}}" in paragraph.text]
    product_marker_paragraphs = [paragraph for paragraph in all_paragraphs if "{{PRODUCTS}}" in paragraph.text]
    kpi_marker_paragraphs = [paragraph for paragraph in all_paragraphs if "{{KPI_TABLE}}" in paragraph.text]
    chart_marker_paragraphs = [paragraph for paragraph in all_paragraphs if "{{CHARTS}}" in paragraph.text]
    for paragraph in all_paragraphs:
        for marker, text in markers.items():
            _replace_paragraph_marker(paragraph, marker, text)

    for paragraph in line_marker_paragraphs:
        _add_table_after(document, paragraph, analysis["lines"])
    for paragraph in product_marker_paragraphs:
        _add_table_after(document, paragraph, analysis["products"])
    kpi_values = pd.DataFrame(
        [
            ("계획 생산수량", totals["계획수량"]),
            ("실제 생산수량", totals["생산수량"]),
            ("생산 달성률(%)", totals["달성률(%)"]),
            ("불량수량", totals["불량수량"]),
            ("불량률(%)", totals["불량률(%)"]),
            ("양품수량", totals["양품수량"]),
            ("누적 설비 정지시간(분)", totals["정지시간(분)"]),
        ],
        columns=["주요 KPI", "분석 결과"],
    )
    for paragraph in kpi_marker_paragraphs:
        _add_table_after(document, paragraph, kpi_values)
    for paragraph in chart_marker_paragraphs:
        _add_images_after(document, paragraph, _chart_images(analysis))
    if issue_frame is not None and not issue_frame.empty:
        document.add_heading("데이터 검증 상세", level=1)
        _add_table_after(document, document.paragraphs[-1], issue_frame)
    for paragraph in document.paragraphs:
        for run in paragraph.runs:
            run.font.name = "맑은 고딕"
            run.font.size = Pt(9)
            if paragraph.style.name.startswith("Heading"):
                run.font.color.rgb = RGBColor(31, 78, 121)

    output = BytesIO()
    document.save(output)
    return output.getvalue()


def unique_output_path(output_dir: Path, stem: str, suffix: str) -> Path:
    output_dir.mkdir(parents=True, exist_ok=True)
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    candidate = output_dir / f"{stem}_{timestamp}{suffix}"
    counter = 1
    while candidate.exists():
        candidate = output_dir / f"{stem}_{timestamp}_{counter}{suffix}"
        counter += 1
    return candidate


def save_bytes_without_overwrite(output_dir: Path, stem: str, suffix: str, content: bytes) -> Path:
    output_dir.mkdir(parents=True, exist_ok=True)
    while True:
        path = unique_output_path(output_dir, stem, suffix)
        try:
            with path.open("xb") as file:
                file.write(content)
            return path
        except FileExistsError:
            continue

