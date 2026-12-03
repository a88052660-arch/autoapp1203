"""Production data validation, analysis, and document generation."""
from __future__ import annotations

from dataclasses import dataclass
from datetime import datetime
from io import BytesIO
from pathlib import Path
import re
import shutil
import tempfile
import os

import pandas as pd
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

os.environ.setdefault("MPLCONFIGDIR", str(Path(__file__).resolve().parent / ".matplotlib"))

REQUIRED = ["일자", "생산라인", "품목", "계획수량", "생산수량", "불량수량", "정지시간(분)"]
ALIASES = {
    "일자": ["일자", "날짜", "생산일자", "생산일", "date"],
    "생산라인": ["생산라인", "라인", "공정라인", "line"],
    "품목": ["품목", "제품", "품명", "제품명", "item", "product"],
    "계획수량": ["계획수량", "생산계획", "계획", "목표수량", "planned quantity"],
    "생산수량": ["생산수량", "실적수량", "실제생산수량", "생산실적", "actual quantity"],
    "불량수량": ["불량수량", "불량", "불량품수량", "defect quantity"],
    "정지시간(분)": ["정지시간(분)", "정지시간", "설비정지시간", "비가동시간(분)", "downtime"],
}
NUMERIC = ["계획수량", "생산수량", "불량수량", "정지시간(분)"]


@dataclass
class LoadedData:
    data: pd.DataFrame
    issues: pd.DataFrame
    files: list[str]
    duplicates_removed: int = 0


def _key(value: object) -> str:
    return re.sub(r"[\s_\-]+", "", str(value).strip().lower())


def normalize_columns(df: pd.DataFrame) -> tuple[pd.DataFrame, list[str]]:
    lookup = {_key(alias): canonical for canonical, aliases in ALIASES.items() for alias in aliases}
    rename = {col: lookup[_key(col)] for col in df.columns if _key(col) in lookup}
    out = df.rename(columns=rename).copy()
    missing = [col for col in REQUIRED if col not in out.columns]
    return out, missing


def validate_data(frames: list[tuple[str, pd.DataFrame]], deduplicate: bool = True) -> LoadedData:
    normalized, issues, names = [], [], []
    for name, raw in frames:
        names.append(name)
        df, missing = normalize_columns(raw)
        if missing:
            issues.append({"파일": name, "행": "-", "항목": "필수 열 누락", "상세": ", ".join(missing)})
            continue
        df = df[REQUIRED].copy()
        df["_source"] = name
        for col in NUMERIC:
            original = df[col]
            cleaned = original.astype(str).str.replace(",", "", regex=False).str.strip()
            converted = pd.to_numeric(cleaned, errors="coerce")
            bad = converted.isna() & original.notna() & cleaned.ne("")
            for idx in df.index[bad]:
                issues.append({"파일": name, "행": int(idx) + 2 if isinstance(idx, int) else str(idx), "항목": "숫자 형식 오류", "상세": f"{col} 값 {original.loc[idx]!r}"})
            for idx in df.index[converted.isna() & ~bad]:
                issues.append({"파일": name, "행": int(idx) + 2 if isinstance(idx, int) else str(idx), "항목": "필수값 누락", "상세": col})
            df[col] = converted
        dates = pd.to_datetime(df["일자"], errors="coerce")
        for idx in df.index[dates.isna()]:
            issues.append({"파일": name, "행": int(idx) + 2 if isinstance(idx, int) else str(idx), "항목": "날짜 형식 오류", "상세": f"일자 값 {df.loc[idx, '일자']!r}"})
        df["일자"] = dates
        for col in ["생산라인", "품목"]:
            df[col] = df[col].astype("string").str.strip()
            for idx in df.index[df[col].isna() | df[col].eq("")]:
                issues.append({"파일": name, "행": int(idx) + 2 if isinstance(idx, int) else str(idx), "항목": "필수값 누락", "상세": col})
        valid_numeric = df[NUMERIC].notna().all(axis=1)
        valid_date = df["일자"].notna()
        valid_text = df[["생산라인", "품목"]].notna().all(axis=1)
        candidate = df[valid_numeric & valid_date & valid_text].copy()
        for col in NUMERIC:
            for idx in candidate.index[candidate[col] < 0]:
                issues.append({"파일": name, "행": int(idx) + 2 if isinstance(idx, int) else str(idx), "항목": "음수 값", "상세": f"{col}={candidate.loc[idx, col]}"})
        for idx in candidate.index[candidate["불량수량"] > candidate["생산수량"]]:
            issues.append({"파일": name, "행": int(idx) + 2 if isinstance(idx, int) else str(idx), "항목": "불량수량 초과", "상세": "불량수량이 생산수량보다 큽니다"})
        # Keep malformed business values visible for review, but exclude from KPI analysis.
        candidate = candidate[(candidate[NUMERIC] >= 0).all(axis=1) & (candidate["불량수량"] <= candidate["생산수량"])]
        normalized.append(candidate)
    combined = pd.concat(normalized, ignore_index=True) if normalized else pd.DataFrame(columns=REQUIRED + ["_source"])
    before = len(combined)
    duplicate_cols = REQUIRED
    duplicates = combined.duplicated(duplicate_cols, keep="first")
    if duplicates.any():
        for _, row in combined[duplicates].iterrows():
            issues.append({"파일": row["_source"], "행": "-", "항목": "중복 데이터", "상세": "동일한 일자·라인·품목·수량 행을 제거했습니다"})
        if deduplicate:
            combined = combined.drop_duplicates(duplicate_cols, keep="first").reset_index(drop=True)
    return LoadedData(combined, pd.DataFrame(issues, columns=["파일", "행", "항목", "상세"]), names, before - len(combined))


def read_excel_files(paths: list[Path], deduplicate: bool = True) -> LoadedData:
    frames, errors = [], []
    for path in paths:
        try:
            book = pd.ExcelFile(path)
            if not book.sheet_names:
                errors.append({"파일": str(path), "행": "-", "항목": "읽을 수 있는 시트 없음", "상세": "빈 Excel 파일입니다"})
            for sheet in book.sheet_names:
                frames.append((f"{path.name} / {sheet}", pd.read_excel(book, sheet_name=sheet)))
        except Exception as exc:
            errors.append({"파일": str(path), "행": "-", "항목": "파일 읽기 오류", "상세": str(exc)})
    loaded = validate_data(frames, deduplicate)
    if errors:
        loaded.issues = pd.concat([loaded.issues, pd.DataFrame(errors)], ignore_index=True)
    loaded.files = [str(p) for p in paths]
    return loaded


def read_uploads(uploads: list) -> LoadedData:
    frames, errors = [], []
    for upload in uploads:
        try:
            book = pd.ExcelFile(upload)
            for sheet in book.sheet_names:
                frames.append((f"{upload.name} / {sheet}", pd.read_excel(book, sheet_name=sheet)))
        except Exception as exc:
            errors.append({"파일": upload.name, "행": "-", "항목": "파일 읽기 오류", "상세": str(exc)})
    loaded = validate_data(frames)
    if errors:
        loaded.issues = pd.concat([loaded.issues, pd.DataFrame(errors)], ignore_index=True)
    loaded.files = [u.name for u in uploads]
    return loaded


def analyze(df: pd.DataFrame, target_pct: float = 100, defect_limit_pct: float = 2) -> dict:
    data = df.copy()
    if data.empty:
        return {"data": data, "kpi": {"계획수량": 0, "생산수량": 0, "달성률(%)": 0.0, "불량수량": 0, "불량률(%)": 0.0, "양품수량": 0, "정지시간(분)": 0}, "line": pd.DataFrame(), "item": pd.DataFrame(), "daily": pd.DataFrame(), "below_target": pd.DataFrame(), "over_defect": pd.DataFrame(), "opinions": ["분석 가능한 데이터가 없습니다."], "target_pct": target_pct, "defect_limit_pct": defect_limit_pct}
    plan, actual, defect = (float(data[c].sum()) for c in ["계획수량", "생산수량", "불량수량"])
    kpi = {"계획수량": plan, "생산수량": actual, "달성률(%)": actual / plan * 100 if plan else 0.0, "불량수량": defect, "불량률(%)": defect / actual * 100 if actual else 0.0, "양품수량": actual - defect, "정지시간(분)": float(data["정지시간(분)"].sum())}
    def group(keys):
        g = data.groupby(keys, dropna=False).agg(계획수량=("계획수량", "sum"), 생산수량=("생산수량", "sum"), 불량수량=("불량수량", "sum"), **{"정지시간(분)": ("정지시간(분)", "sum")}).reset_index()
        g["달성률(%)"] = (g["생산수량"].div(g["계획수량"].where(g["계획수량"] != 0)) * 100).fillna(0)
        g["불량률(%)"] = (g["불량수량"].div(g["생산수량"].where(g["생산수량"] != 0)) * 100).fillna(0)
        g["양품수량"] = g["생산수량"] - g["불량수량"]
        return g
    line, item = group("생산라인"), group("품목")
    daily = group("일자").sort_values("일자")
    below, over = line[line["달성률(%)"] < target_pct].copy(), line[line["불량률(%)"] > defect_limit_pct].copy()
    opinions = [f"전체 달성률은 {kpi['달성률(%)']:.1f}%로 설정 목표 {target_pct:.1f}% {'달성' if kpi['달성률(%)'] >= target_pct else '미달'}입니다.", f"전체 불량률은 {kpi['불량률(%)']:.2f}%로 허용 기준 {defect_limit_pct:.2f}% {'이내' if kpi['불량률(%)'] <= defect_limit_pct else '초과'}입니다."]
    if not line.empty:
        best = line.sort_values("달성률(%)", ascending=False).iloc[0]
        opinions.append(f"달성률이 가장 높은 라인은 {best['생산라인']}({best['달성률(%)']:.1f}%)입니다.")
        if not below.empty:
            opinions.append("목표 미달 라인: " + ", ".join(f"{r['생산라인']}({r['달성률(%)']:.1f}%)" for _, r in below.iterrows()) + ". 생산계획, 가동 및 자재 현황을 확인하세요.")
        if not over.empty:
            opinions.append("불량률 기준 초과 라인: " + ", ".join(f"{r['생산라인']}({r['불량률(%)']:.2f}%)" for _, r in over.iterrows()) + ". 품목·공정·검사 이력을 추가 확인하세요.")
    if kpi["정지시간(분)"] > 0:
        opinions.append(f"누적 정지시간은 {kpi['정지시간(분)']:,.0f}분입니다. 정지 원인 코드와 설비 이력 확인이 필요합니다.")
    opinions.append("원인 데이터가 제공되지 않아 원인을 단정하지 않았습니다. 해당 라인의 교대·설비·자재·품질 기록을 함께 확인하세요.")
    return {"data": data, "kpi": kpi, "line": line, "item": item, "daily": daily, "below_target": below, "over_defect": over, "opinions": opinions, "target_pct": target_pct, "defect_limit_pct": defect_limit_pct}


def _style_sheet(ws):
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    for cell in ws[1]:
        cell.fill = PatternFill("solid", fgColor="17365D")
        cell.font = Font(color="FFFFFF", bold=True)
        cell.alignment = Alignment(horizontal="center")
    for col in ws.columns:
        letter = get_column_letter(col[0].column)
        width = min(34, max(12, max(len(str(c.value or "")) for c in col) + 2))
        ws.column_dimensions[letter].width = width


def make_excel(analysis: dict, issues: pd.DataFrame) -> bytes:
    wb = Workbook(); ws = wb.active; ws.title = "종합 요약"
    ws.append(["생산실적 분석 요약", "값"])
    for key, val in analysis["kpi"].items(): ws.append([key, val])
    ws.append([]); ws.append(["자동 분석 의견"])
    for opinion in analysis["opinions"]: ws.append([opinion])
    for title, key in [("통합 생산실적", "data"), ("생산라인별 분석", "line"), ("제품별 분석", "item"), ("날짜별 분석", "daily")]:
        tab = wb.create_sheet(title); data = analysis[key].copy()
        if key == "data" and "_source" in data: data = data.drop(columns="_source")
        if key == "daily" and "일자" in data: data["일자"] = data["일자"].dt.strftime("%Y-%m-%d")
        tab.append(list(data.columns))
        for row in data.itertuples(index=False, name=None): tab.append(list(row))
    tab = wb.create_sheet("이상 항목 및 데이터 검증 결과")
    tab.append(list(issues.columns) if len(issues.columns) else ["파일", "행", "항목", "상세"])
    for row in issues.itertuples(index=False, name=None): tab.append(list(row))
    for sheet in wb.worksheets:
        _style_sheet(sheet)
        if sheet.title in ("생산라인별 분석", "제품별 분석"):
            headers = {c.value: c.column for c in sheet[1]}
            for row in range(2, sheet.max_row + 1):
                ach = sheet.cell(row, headers["달성률(%)"]).value
                defect = sheet.cell(row, headers["불량률(%)"]).value
                if (ach is not None and ach < analysis.get("target_pct", 100)) or (defect is not None and defect > analysis.get("defect_limit_pct", 2)):
                    for c in sheet[row]: c.fill = PatternFill("solid", fgColor="FCE4D6")
        for row in sheet.iter_rows(min_row=2):
            for cell in row:
                if isinstance(cell.value, (float, int)): cell.number_format = "#,##0.00;[Red]-#,##0.00;–"
    bio = BytesIO(); wb.save(bio); return bio.getvalue()


def create_template(path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    doc = Document(); doc.add_heading("생산실적 분석 보고서", 0)
    doc.add_paragraph("작성일: {{작성일}}    분석 기간: {{분석기간}}")
    for heading, token in [("분석 개요", "{{개요}}"), ("종합 생산실적 및 주요 KPI", "{{KPI}}"), ("생산라인별 실적 분석", "{{라인표}}"), ("제품별 실적 분석", "{{제품표}}"), ("주요 문제점 및 확인 사항", "{{이슈}}"), ("종합 분석 의견", "{{의견}}"), ("개선방안 및 후속 조치", "{{조치}}")]:
        doc.add_heading(heading, level=1); doc.add_paragraph(token)
    doc.save(path)


def make_docx(analysis: dict, template_path: Path | None = None, chart_paths: list[Path] | None = None) -> bytes:
    if template_path and template_path.exists(): doc = Document(template_path)
    else: doc = Document()
    # Fill known placeholders without rebuilding the template layout.
    start = analysis["data"]["일자"].min().strftime("%Y-%m-%d") if not analysis["data"].empty else "-"
    end = analysis["data"]["일자"].max().strftime("%Y-%m-%d") if not analysis["data"].empty else "-"
    replacements = {"{{작성일}}": datetime.now().strftime("%Y-%m-%d"), "{{분석기간}}": f"{start} ~ {end}", "{{개요}}": f"유효 데이터 {len(analysis['data']):,}건을 집계했습니다. 비율은 수량 합계 기준 가중 비율로 계산했습니다.", "{{KPI}}": "\n".join(f"{k}: {v:,.2f}" for k, v in analysis["kpi"].items()), "{{라인표}}": "라인별 상세는 첨부 분석 Excel을 참조하세요.", "{{제품표}}": "제품별 상세는 첨부 분석 Excel을 참조하세요.", "{{이슈}}": "\n".join(analysis["opinions"]), "{{의견}}": "\n".join(analysis["opinions"]), "{{조치}}": "목표 미달 및 불량률 기준 초과 라인의 작업·검사 기록을 확인하고, 정지 이력과 계획 변경 내역을 대조한 뒤 개선 담당자와 완료 기한을 지정하세요."}
    def fill_paragraph(paragraph):
        for run in paragraph.runs:
            for token, value in replacements.items():
                if token in run.text: run.text = run.text.replace(token, value)
    for p in doc.paragraphs:
        fill_paragraph(p)
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs: fill_paragraph(p)
    # Append a reliably complete, readable report body; template pages and styles remain intact.
    doc.add_page_break(); doc.add_heading("자동 생성 분석 결과", level=1)
    doc.add_paragraph(f"분석 기간: {start} ~ {end} | 분석 데이터: {len(analysis['data']):,}건")
    table = doc.add_table(rows=1, cols=2); table.style = "Light Shading Accent 1"
    table.rows[0].cells[0].text, table.rows[0].cells[1].text = "지표", "값"
    for k, v in analysis["kpi"].items():
        cells = table.add_row().cells; cells[0].text = k; cells[1].text = f"{v:,.2f}"
    for title, key in [("생산라인별 실적 분석", "line"), ("제품별 실적 분석", "item")]:
        doc.add_heading(title, level=2); frame = analysis[key]
        t = doc.add_table(rows=1, cols=min(len(frame.columns), 7)); t.style = "Light Shading Accent 1"
        cols = list(frame.columns[:7])
        for i, col in enumerate(cols): t.rows[0].cells[i].text = str(col)
        for _, row in frame.iterrows():
            cells = t.add_row().cells
            for i, col in enumerate(cols): cells[i].text = f"{row[col]:,.2f}" if isinstance(row[col], (int, float)) else str(row[col])
    doc.add_heading("종합 분석 의견 및 후속 조치", level=2)
    for opinion in analysis["opinions"]: doc.add_paragraph(opinion, style="List Bullet")
    doc.add_paragraph(replacements["{{조치}}"])
    for path in chart_paths or []:
        if path.exists():
            doc.add_heading(path.stem, level=2); doc.add_picture(str(path), width=Inches(6.2))
    if chart_paths is None:
        try:
            import matplotlib
            matplotlib.use("Agg")
            import matplotlib.pyplot as plt
            plt.rcParams["font.family"] = "Malgun Gothic"
            plt.rcParams["axes.unicode_minus"] = False
            for title, frame, x, y in [("일자별 생산실적 추이", analysis["daily"], "일자", "생산수량"), ("생산라인별 생산수량", analysis["line"], "생산라인", "생산수량")]:
                if frame.empty: continue
                fig, ax = plt.subplots(figsize=(8, 3.6)); ax.bar(frame[x].astype(str), frame[y], color="#2878B5")
                ax.set_title(title); ax.set_ylabel(y); ax.tick_params(axis="x", rotation=25); fig.tight_layout()
                image = BytesIO(); fig.savefig(image, format="png", dpi=130); plt.close(fig); image.seek(0)
                doc.add_heading(title, level=2); doc.add_picture(image, width=Inches(6.2))
        except ImportError:
            pass
    bio = BytesIO(); doc.save(bio); return bio.getvalue()


def save_outputs(analysis: dict, issues: pd.DataFrame, output_dir: Path, template_path: Path | None = None) -> tuple[Path, Path]:
    output_dir.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
    docx_path, xlsx_path = output_dir / f"생산실적_보고서_{stamp}.docx", output_dir / f"생산실적_분석_{stamp}.xlsx"
    chart_paths = []
    try:
        import matplotlib
        matplotlib.use("Agg")
        import matplotlib.pyplot as plt
        plt.rcParams["font.family"] = "Malgun Gothic"
        plt.rcParams["axes.unicode_minus"] = False
        with tempfile.TemporaryDirectory() as temp:
            temp_dir = Path(temp)
            for title, frame, x, y, filename in [
                ("일자별 생산실적 추이", analysis["daily"], "일자", "생산수량", "daily.png"),
                ("생산라인별 생산수량", analysis["line"], "생산라인", "생산수량", "line.png"),
            ]:
                if not frame.empty:
                    fig, ax = plt.subplots(figsize=(8, 3.6))
                    ax.bar(frame[x].astype(str), frame[y], color="#2878B5")
                    ax.set_title(title); ax.set_ylabel(y); ax.tick_params(axis="x", rotation=25); fig.tight_layout()
                    chart = temp_dir / filename; fig.savefig(chart, dpi=130); plt.close(fig); chart_paths.append(chart)
            docx_path.write_bytes(make_docx(analysis, template_path, chart_paths))
    except ImportError:
        docx_path.write_bytes(make_docx(analysis, template_path))
    xlsx_path.write_bytes(make_excel(analysis, issues))
    return docx_path, xlsx_path
