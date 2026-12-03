# 제조기업 생산실적 분석 및 업무 보고서 자동화

Excel 생산실적을 여러 파일에서 통합하고 품질 검증, KPI 계산, 인터랙티브 대시보드, Word 보고서와 Excel 분석 자료 생성까지 수행하는 한국어 업무용 앱입니다. 생성형 AI, API 키, DB, OCR, 유료 서비스는 사용하지 않습니다.

## 1. 입력 데이터 형식

필수 열은 `일자`, `생산라인`, `품목`, `계획수량`, `생산수량`, `불량수량`, `정지시간(분)`입니다. 첫 번째 행을 열 제목으로 둡니다. 열 순서는 달라도 됩니다. `날짜`, `생산일자`, `라인`, `제품`, `계획`, `실적수량`, `정지시간` 같은 자주 쓰는 별칭도 인식합니다. 한 파일의 각 시트를 읽고 여러 파일을 합칩니다.

결측/형식 오류, 음수 수량 또는 정지시간, 불량수량이 생산수량보다 큰 행은 검증 결과에 남기고 KPI 분석에서는 제외합니다. 동일한 필수 열 값이 모두 같은 행은 중복으로 표시하고 첫 행만 남깁니다. 원본 파일은 변경하지 않습니다. 비율은 각각 합계 수량을 이용해 계산하며 분모가 0일 때 0%로 표시합니다.

## 2. Windows 설치 및 로컬 실행

1. Python 3.13을 설치할 때 **Add Python to PATH**를 선택합니다.
2. 이 `manufacturing_ax` 폴더에서 PowerShell을 엽니다.
3. 가상환경을 만들고 활성화합니다.

```powershell
py -3.13 -m venv .venv
.venv\Scripts\Activate.ps1
python -m pip install --upgrade pip
pip install -r requirements.txt
```

4. `input` 폴더에 Excel 파일을 복사합니다.
5. `run_local.bat`을 더블클릭하거나 다음 명령을 실행합니다.

```powershell
streamlit run app.py
```

실습용 Excel 입력과 기본 Word 양식은 설치 후 다음 명령으로 만듭니다.

```powershell
python prepare_examples.py
```

브라우저 화면에서 **파일 업로드** 또는 **로컬 폴더**를 선택합니다. 로컬 폴더 선택은 PC 내부 파일을 읽는 로컬 실행 기능입니다. 분석 기간, 라인, 제품, 목표 달성률과 불량률 기준은 KPI·그래프·표·의견·다운로드 파일에 함께 반영됩니다. 로컬 폴더 모드에서는 `output` 저장 버튼도 사용할 수 있습니다.

## 3. 폴더 일괄 처리

Excel 파일을 `input`에 넣고 `run_batch.bat`을 더블클릭하거나 실행합니다.

```powershell
.venv\Scripts\python.exe batch.py
```

분석 결과는 `output`에 생성됩니다. 파일명에 년월일·시분초·마이크로초를 붙여 덮어쓰지 않도록 합니다. 입력 파일이 없거나 유효 데이터가 없으면 오류를 출력하고 종료 코드를 반환합니다.

## 4. Word 표준 양식

`templates/report_template.docx`는 회사 양식 위치입니다. 첫 앱/배치 실행 때 기본 양식이 자동 생성됩니다. 회사가 쓰는 DOCX 양식으로 교체하고 아래 자리표시자를 일반 문단 또는 표 셀에 배치하면 값이 채워집니다.

`{{작성일}}`, `{{분석기간}}`, `{{개요}}`, `{{KPI}}`, `{{라인표}}`, `{{제품표}}`, `{{이슈}}`, `{{의견}}`, `{{조치}}`

기존 문서의 문단/표/스타일을 유지하고, 완전한 KPI·라인/제품 표와 분석 의견을 문서 뒤에 추가합니다. 페이지 머리글/바닥글 내 자리표시자는 현재 자동 치환 대상이 아닙니다.

## 5. Streamlit Community Cloud 배포

1. GitHub 저장소에 `manufacturing_ax` 폴더의 코드와 `requirements.txt`를 올립니다.
2. Streamlit Community Cloud에서 저장소와 브랜치를 연결하고 앱 파일을 `app.py`로 지정합니다.
3. 배포된 앱에서 Excel을 업로드해 사용합니다. 클라우드 앱은 사용자의 PC 폴더 경로에 접근하지 않으며, 로컬 폴더 모드로 서버의 임의 경로를 선택할 수 없습니다.

무료 클라우드 인스턴스의 저장 공간은 영구 보관용이 아닙니다. 생성 결과는 다운로드해 보관하세요.

## 6. GitHub에 올리기

Git을 설치한 후 프로젝트 폴더에서:

```powershell
git init
git add .
git commit -m "생산실적 분석 자동화 앱 추가"
git branch -M main
git remote add origin https://github.com/사용자명/저장소명.git
git push -u origin main
```

## 7. 프로젝트 구성

```text
manufacturing_ax/
├── app.py                 # Streamlit 대시보드
├── report_engine.py       # 통합·검증·분석·문서 생성
├── batch.py               # 폴더 일괄 실행
├── prepare_examples.py    # 실습 Excel 및 기본 Word 양식 생성
├── requirements.txt
├── README.md
├── run_local.bat
├── run_batch.bat
├── input/                 # 로컬 입력 파일
├── templates/             # Word 표준 양식
├── output/                # 로컬 결과
└── examples/              # 실습 입력 및 예제 결과
```

## 검증 범위

저장소에 첨부 엑셀 파일이 포함되지 않아 그 파일의 실제 열, 행 수와 업무 KPI는 검증할 수 없습니다. 또한 실행 환경에 Python 런타임이 없어 이 대화 환경에서 패키지 설치, Streamlit 구동, Word/Excel 파일 열기 테스트와 ZIP 생성을 실행하지 못했습니다. 프로젝트 실행 후 실습 파일로 확인할 수 있도록 작성했으며, 고객 데이터로 실제 수치 검증이 필요합니다.
