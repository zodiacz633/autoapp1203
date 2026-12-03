from __future__ import annotations

import os
from pathlib import Path
from datetime import datetime

import pandas as pd
import plotly.express as px
import streamlit as st

from report_engine import DataLoadError, analyze, build_excel, build_word, filter_data, load_sources, make_opinions


ROOT = Path(__file__).resolve().parent
TEMPLATE = ROOT / "templates" / "report_template.docx"
st.set_page_config(page_title="제조 생산실적 분석", page_icon="🏭", layout="wide")
st.markdown(
    """
    <style>
    .block-container {padding-top: 1.4rem; padding-bottom: 2rem;}
    [data-testid="stMetric"] {background:#f5f8fc; border:1px solid #e3eaf3; padding:16px; border-radius:12px;}
    .status-note {padding:12px 16px; background:#eef4fb; border-left:4px solid #2e75b6; border-radius:5px;}
    </style>
    """,
    unsafe_allow_html=True,
)

st.title("🏭 제조기업 생산실적 분석")
st.caption("엑셀 데이터를 통합·검증하고, 선택한 조건에 맞는 분석과 업무 보고서를 생성합니다.")

is_local_mode = os.environ.get("MANUFACTURING_AX_LOCAL_MODE") == "1"
with st.sidebar:
    st.header("분석 데이터")
    uploaded_files = st.file_uploader(
        "생산실적 엑셀 파일 (여러 파일 선택 가능)",
        type=["xlsx", "xlsm", "xls"],
        accept_multiple_files=True,
        help="필수 열: 일자, 생산라인, 품목, 계획수량, 생산수량, 불량수량, 정지시간(분)",
    )
    source_pairs: list[tuple[str, bytes]] = [(file.name, file.getvalue()) for file in uploaded_files]
    if is_local_mode:
        st.subheader("로컬 폴더 불러오기")
        folder_text = st.text_input("분석 대상 폴더 경로", value=str(ROOT / "input"))
        if st.button("폴더 엑셀 파일 탐색"):
            folder = Path(folder_text).expanduser()
            if not folder.is_dir():
                st.error(f"폴더를 찾을 수 없습니다: {folder}")
            else:
                found = sorted(
                    path for path in folder.iterdir()
                    if path.is_file() and path.suffix.lower() in {".xlsx", ".xlsm", ".xls"} and not path.name.startswith("~$")
                )
                if found:
                    st.session_state["folder_sources"] = [(path.name, path.read_bytes()) for path in found]
                    st.success(f"{len(found)}개 파일을 불러왔습니다.")
                else:
                    st.warning("선택한 폴더에 엑셀 파일이 없습니다.")
        if st.session_state.get("folder_sources") and not uploaded_files:
            source_pairs = st.session_state["folder_sources"]
    st.divider()
    target = st.number_input("생산 달성률 목표 기준 (%)", min_value=0.0, max_value=300.0, value=100.0, step=1.0)
    defect_limit = st.number_input("허용 불량률 기준 (%)", min_value=0.0, max_value=100.0, value=2.0, step=0.1)

if not source_pairs:
    st.info("사이드바에서 엑셀 파일을 업로드하거나, 로컬 실행 모드에서 input 폴더를 불러오세요.")
    st.markdown(
        f'<div class="status-note">실습용 파일: <code>{ROOT / "examples" / "production_sample.xlsx"}</code></div>',
        unsafe_allow_html=True,
    )
    st.stop()

try:
    with st.spinner("파일을 읽고 데이터를 검증하는 중입니다..."):
        data, validation, loaded_names = load_sources(source_pairs)
except DataLoadError as exc:
    st.error(f"분석 가능한 데이터가 없습니다. 파일의 필수 열과 형식을 확인하세요. 상세: {exc}")
    st.stop()

if data.empty:
    st.error("파일은 읽었지만 분석 가능한 데이터 행이 없습니다. 아래 검증 오류를 수정한 뒤 다시 시도하세요.")
    if not validation.empty:
        st.dataframe(validation, use_container_width=True, hide_index=True)
    st.stop()

with st.sidebar:
    st.subheader("분석 조건")
    min_date = data["일자"].min().date()
    max_date = data["일자"].max().date()
    date_range = st.date_input("분석 기간", value=(min_date, max_date), min_value=min_date, max_value=max_date)
    lines = ["전체"] + sorted(data["생산라인"].dropna().unique().tolist())
    products = ["전체"] + sorted(data["품목"].dropna().unique().tolist())
    selected_lines = st.multiselect("생산라인", lines, default=["전체"])
    selected_products = st.multiselect("제품", products, default=["전체"])

if isinstance(date_range, tuple) and len(date_range) == 2:
    start_date, end_date = date_range
else:
    start_date = end_date = date_range
filtered = filter_data(data, start_date, end_date, selected_lines, selected_products)

result = analyze(filtered, target, defect_limit)
opinions = make_opinions(result, validation)
totals = result["totals"]
st.caption(f"분석 파일 {len(loaded_names)}개 · 분석 행 {len(filtered):,}개 · 선택 기간 {start_date} ~ {end_date}")
if not validation.empty:
    st.warning(f"데이터 검증에서 {len(validation)}건이 발견되었습니다. 오류 행은 분석에서 제외했으며, 중복 행은 제거했습니다.")

kpi_columns = st.columns(7)
kpis = [
    ("계획 생산수량", f"{totals['계획수량']:,.0f}"),
    ("실제 생산수량", f"{totals['생산수량']:,.0f}"),
    ("생산 달성률", f"{totals['달성률(%)']:.1f}%"),
    ("불량수량", f"{totals['불량수량']:,.0f}"),
    ("불량률", f"{totals['불량률(%)']:.2f}%"),
    ("양품수량", f"{totals['양품수량']:,.0f}"),
    ("누적 정지시간", f"{totals['정지시간(분)']:,.0f}분"),
]
for column, (label, value) in zip(kpi_columns, kpis):
    column.metric(label, value)

tab_dashboard, tab_analysis, tab_data, tab_reports = st.tabs(["대시보드", "자동 분석", "데이터 확인", "보고서 생성"])
with tab_dashboard:
    left, right = st.columns(2)
    with left:
        if not result["daily"].empty:
            fig = px.line(result["daily"], x="일자", y=["계획수량", "생산수량"], markers=True, title="일자별 계획 대비 생산실적")
            st.plotly_chart(fig, use_container_width=True)
        if not result["lines"].empty:
            fig = px.bar(result["lines"], x="생산라인", y=["계획수량", "생산수량"], barmode="group", title="생산라인별 계획 대비 실적")
            st.plotly_chart(fig, use_container_width=True)
        if not result["products"].empty:
            fig = px.bar(result["products"], x="품목", y="생산수량", title="제품별 생산수량")
            st.plotly_chart(fig, use_container_width=True)
    with right:
        if not result["lines"].empty:
            fig = px.bar(result["lines"], x="생산라인", y="불량률(%)", title="생산라인별 불량률", color="불량률(%)", color_continuous_scale="RdYlGn_r")
            st.plotly_chart(fig, use_container_width=True)
        if not result["products"].empty:
            fig = px.bar(result["products"], x="품목", y="불량률(%)", title="제품별 불량률", color="불량률(%)", color_continuous_scale="RdYlGn_r")
            st.plotly_chart(fig, use_container_width=True)
        if not result["lines"].empty:
            fig = px.bar(result["lines"], x="생산라인", y="정지시간(분)", title="생산라인별 설비 정지시간", color="정지시간(분)", color_continuous_scale="Oranges")
            st.plotly_chart(fig, use_container_width=True)

with tab_analysis:
    st.subheader("규칙 기반 자동 분석 의견")
    for sentence in opinions["summary"]:
        st.write(f"• {sentence}")
    for sentence in opinions["concerns"]:
        st.write(f"• {sentence}")
    st.subheader("후속 조치 및 개선방안")
    for sentence in opinions["actions"]:
        st.write(f"• {sentence}")
    left, right = st.columns(2)
    with left:
        st.markdown("**생산라인별 분석**")
        st.dataframe(result["lines"], use_container_width=True, hide_index=True)
        st.markdown("**목표 달성률 미달**")
        st.dataframe(result["below_target"], use_container_width=True, hide_index=True)
    with right:
        st.markdown("**제품별 분석**")
        st.dataframe(result["products"], use_container_width=True, hide_index=True)
        st.markdown("**허용 불량률 초과**")
        st.dataframe(result["above_defect"], use_container_width=True, hide_index=True)
with tab_data:
    st.subheader("통합 데이터 미리보기")
    st.write("분석 대상 파일:", ", ".join(loaded_names))
    st.dataframe(filtered.drop(columns=["__source", "__row"], errors="ignore"), use_container_width=True, hide_index=True)
    st.subheader("데이터 검증 결과")
    if validation.empty:
        st.success("검증 오류나 중복 행이 없습니다.")
    else:
        st.dataframe(validation, use_container_width=True, hide_index=True)
with tab_reports:
    st.subheader("현재 분석 조건으로 보고서 생성")
    st.caption("분석 기간·라인·제품 필터와 기준값은 화면의 KPI, 그래프, 의견 및 다운로드 보고서에 동일하게 적용됩니다.")
    with st.spinner("Word 및 Excel 보고서를 생성하는 중입니다..."):
        word_bytes = build_word(result, validation, TEMPLATE)
        excel_bytes = build_excel(result, validation)
    filename_stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    c1, c2 = st.columns(2)
    c1.download_button("Word 보고서 다운로드", word_bytes, file_name=f"생산실적_분석보고서_{filename_stamp}.docx", mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document", use_container_width=True)
    c2.download_button("Excel 분석 자료 다운로드", excel_bytes, file_name=f"생산실적_분석자료_{filename_stamp}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True)
    if is_local_mode:
        if st.button("output 폴더에 두 파일 저장", type="primary"):
            from report_engine import save_bytes_without_overwrite
            word_path = save_bytes_without_overwrite(ROOT / "output", "생산실적_분석보고서", ".docx", word_bytes)
            excel_path = save_bytes_without_overwrite(ROOT / "output", "생산실적_분석자료", ".xlsx", excel_bytes)
            st.success(f"저장 완료: {word_path.name}, {excel_path.name}")
