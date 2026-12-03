"""Create the editable Word template and Excel practice input."""
from pathlib import Path
import pandas as pd
from report_engine import create_template

ROOT = Path(__file__).resolve().parent
csv_path = ROOT / "examples" / "실습_생산실적.csv"
xlsx_path = ROOT / "examples" / "실습_생산실적.xlsx"
pd.read_csv(csv_path).to_excel(xlsx_path, index=False, sheet_name="생산실적")
create_template(ROOT / "templates" / "report_template.docx")
print(f"생성 완료: {xlsx_path}")
print(f"생성 완료: {ROOT / 'templates' / 'report_template.docx'}")
