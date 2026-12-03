from __future__ import annotations

from pathlib import Path
import streamlit as st
import plotly.express as px
import pandas as pd

from report_engine import analyze, create_template, make_docx, make_excel, read_excel_files, read_uploads

ROOT = Path(__file__).resolve().parent
TEMPLATE_PATH = ROOT / "templates" / "report_template.docx"
if not TEMPLATE_PATH.exists(): create_template(TEMPLATE_PATH)
st.set_page_config(page_title="생산실적 업무 자동화", page_icon="🏭", layout="wide")
st.markdown("""<style>
.stApp {background:#f5f7fb}.block-container{padding-top:1.4rem;max-width:1500px}
[data-testid="stMetric"]{background:white;padding:16px;border:1px solid #e5eaf1;border-radius:12px;box-shadow:0 2px 8px #1831530a}
h1,h2,h3{color:#17365d}
</style>""", unsafe_allow_html=True)
st.title("🏭 생산실적 분석 및 업무 보고서")
st.caption("생산 데이터를 통합·검증하고, 같은 분석 조건으로 대시보드와 보고서를 생성합니다.")

with st.sidebar:
    st.header("데이터 입력")
    mode = st.radio("실행 환경", ["파일 업로드", "로컬 폴더"], help="클라우드에서는 파일 업로드를 사용하세요.")
    uploads = []; folder = None
    if mode == "파일 업로드":
        uploads = st.file_uploader("Excel 파일 선택 (여러 파일 가능)", type=["xlsx", "xlsm", "xls"], accept_multiple_files=True)
    else:
        folder_text = st.text_input("분석 폴더 경로", value=str(ROOT / "input"))
        folder = Path(folder_text).expanduser()
    st.divider(); st.header("분석 기준")
    target_pct = st.number_input("생산 달성률 목표 (%)", min_value=0.0, max_value=1000.0, value=100.0, step=1.0)
    defect_limit = st.number_input("불량률 허용 기준 (%)", min_value=0.0, max_value=100.0, value=2.0, step=0.1)

loaded = None
if mode == "파일 업로드":
    if uploads:
        with st.spinner("파일을 읽고 데이터 품질을 확인하고 있습니다..."): loaded = read_uploads(uploads)
else:
    if folder and folder.is_dir():
        paths = sorted([*folder.glob("*.xlsx"), *folder.glob("*.xlsm"), *folder.glob("*.xls")])
        if paths:
            with st.spinner(f"{len(paths)}개 파일을 통합하고 있습니다..."): loaded = read_excel_files(paths)
        else: st.info(f"{folder} 폴더에 Excel 파일이 없습니다. 파일을 복사한 뒤 새로고침하세요.")
    else: st.error("지정한 폴더를 찾을 수 없습니다.")

if loaded is None:
    st.info("왼쪽에서 Excel 파일을 업로드하거나 로컬 분석 폴더를 선택하세요.")
    st.markdown("**필수 열:** 일자, 생산라인, 품목, 계획수량, 생산수량, 불량수량, 정지시간(분)")
    st.stop()

st.subheader("파일 및 데이터 확인")
st.write("분석 대상 파일: " + (", ".join(Path(f).name for f in loaded.files) if loaded.files else "없음"))
if loaded.data.empty:
    st.error("분석 가능한 데이터가 없습니다. 아래 검증 결과에서 오류 원인을 확인하세요.")
    if not loaded.issues.empty: st.dataframe(loaded.issues, use_container_width=True)
    st.stop()

data = loaded.data.copy()
date_min, date_max = data["일자"].min().date(), data["일자"].max().date()
with st.sidebar:
    date_range = st.date_input("분석 기간", value=(date_min, date_max), min_value=date_min, max_value=date_max)
    lines = st.multiselect("생산라인", sorted(data["생산라인"].dropna().unique()), default=sorted(data["생산라인"].dropna().unique()))
    items = st.multiselect("제품", sorted(data["품목"].dropna().unique()), default=sorted(data["품목"].dropna().unique()))
if isinstance(date_range, tuple) and len(date_range) == 2:
    start, end = map(pd.Timestamp, date_range)
    data = data[data["일자"].between(start, end + pd.Timedelta(days=1) - pd.Timedelta(microseconds=1))]
data = data[data["생산라인"].isin(lines) & data["품목"].isin(items)]
result = analyze(data, target_pct, defect_limit)

st.subheader("핵심 생산 KPI")
k = result["kpi"]
cols = st.columns(4)
for col, label, value in zip(cols, ["계획 생산수량", "실제 생산수량", "생산 달성률", "불량수량"], [f"{k['계획수량']:,.0f}", f"{k['생산수량']:,.0f}", f"{k['달성률(%)']:.1f}%", f"{k['불량수량']:,.0f}"]): col.metric(label, value)
cols = st.columns(3)
for col, label, value in zip(cols, ["불량률", "양품수량", "누적 설비 정지시간"], [f"{k['불량률(%)']:.2f}%", f"{k['양품수량']:,.0f}", f"{k['정지시간(분)']:,.0f}분"]): col.metric(label, value)

if data.empty:
    st.warning("선택한 조건에 해당하는 데이터가 없습니다.")
else:
    a, b = st.columns(2)
    with a:
        st.plotly_chart(px.line(result["daily"], x="일자", y="생산수량", markers=True, title="일자별 생산실적 추이"), use_container_width=True)
        st.plotly_chart(px.bar(result["line"], x="생산라인", y="불량률(%)", color="불량률(%)", title="생산라인별 불량률"), use_container_width=True)
        st.plotly_chart(px.bar(result["item"], x="품목", y="생산수량", title="제품별 생산수량"), use_container_width=True)
    with b:
        line_long = result["line"].melt(id_vars="생산라인", value_vars=["계획수량", "생산수량"], var_name="구분", value_name="수량")
        st.plotly_chart(px.bar(line_long, x="생산라인", y="수량", color="구분", barmode="group", title="생산라인별 계획 대비 실적"), use_container_width=True)
        st.plotly_chart(px.bar(result["item"], x="품목", y="불량률(%)", title="제품별 불량률"), use_container_width=True)
        st.plotly_chart(px.bar(result["line"], x="생산라인", y="정지시간(분)", title="생산라인별 설비 정지시간"), use_container_width=True)

st.subheader("분석표 및 관리 대상")
t1, t2, t3 = st.tabs(["라인별", "제품별", "목표·불량 기준 확인"])
with t1: st.dataframe(result["line"], use_container_width=True, hide_index=True)
with t2: st.dataframe(result["item"], use_container_width=True, hide_index=True)
with t3:
    st.caption(f"목표 달성률 {target_pct:.1f}% 미만 또는 불량률 {defect_limit:.2f}% 초과")
    st.dataframe(pd.concat([result["below_target"].assign(상태="목표 미달"), result["over_defect"].assign(상태="불량률 초과")]).drop_duplicates(), use_container_width=True, hide_index=True)
if not loaded.issues.empty:
    with st.expander(f"데이터 검증 결과 ({len(loaded.issues)}건)"):
        st.dataframe(loaded.issues, use_container_width=True, hide_index=True)
else: st.success("데이터 검증에서 입력 오류나 중복 항목을 발견하지 않았습니다.")

st.subheader("자동 분석 의견")
for opinion in result["opinions"]: st.markdown(f"- {opinion}")
st.subheader("보고서 생성 및 다운로드")
docx_bytes = make_docx(result, TEMPLATE_PATH)
xlsx_bytes = make_excel(result, loaded.issues)
c1, c2 = st.columns(2)
c1.download_button("Word 보고서 다운로드", docx_bytes, file_name="생산실적_분석보고서.docx", mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document", use_container_width=True)
c2.download_button("Excel 분석 자료 다운로드", xlsx_bytes, file_name="생산실적_분석자료.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True)
if mode == "로컬 폴더":
    from report_engine import save_outputs
    if st.button("output 폴더에 보고서 저장", type="primary"):
        docx_path, xlsx_path = save_outputs(result, loaded.issues, ROOT / "output", TEMPLATE_PATH)
        st.success(f"저장 완료: {docx_path.name}, {xlsx_path.name}")
