from pathlib import Path
import sys
from report_engine import read_excel_files, analyze, save_outputs, create_template

ROOT = Path(__file__).resolve().parent
input_dir, output_dir = ROOT / "input", ROOT / "output"
input_dir.mkdir(exist_ok=True); output_dir.mkdir(exist_ok=True)
files = sorted([*input_dir.glob("*.xlsx"), *input_dir.glob("*.xlsm"), *input_dir.glob("*.xls")])
if not files:
    print(f"처리할 Excel 파일이 없습니다: {input_dir}")
    print("input 폴더에 생산실적 파일을 넣고 다시 실행하세요.")
    sys.exit(1)
print(f"입력 파일 {len(files)}개를 처리합니다.")
loaded = read_excel_files(files)
if not loaded.issues.empty:
    print(f"검증/읽기 경고 {len(loaded.issues)}건:")
    for _, issue in loaded.issues.iterrows(): print(f"- [{issue['항목']}] {issue['파일']} 행 {issue['행']}: {issue['상세']}")
if loaded.data.empty:
    print("유효한 데이터가 없어 보고서를 만들지 않았습니다.")
    sys.exit(2)
result = analyze(loaded.data)
template = ROOT / "templates" / "report_template.docx"
if not template.exists():
    create_template(template)
docx_path, xlsx_path = save_outputs(result, loaded.issues, output_dir, template)
print("분석 완료")
for key, value in result["kpi"].items(): print(f"{key}: {value:,.2f}")
print(f"Word: {docx_path}"); print(f"Excel: {xlsx_path}")
