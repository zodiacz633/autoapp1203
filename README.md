# 제조기업 생산실적 분석 및 업무 보고서 자동화

Streamlit 웹앱과 폴더 일괄 실행 도구입니다. 여러 생산실적 Excel 파일을 통합·검증하고, 선택한 분석 조건으로 KPI, 시각화, Word 보고서와 Excel 분석 자료를 생성합니다. 유료 API, 외부 DB, OCR은 사용하지 않습니다.

> **첨부 데이터 안내:** 프로젝트를 구성할 때 작업 폴더에서 사용자 첨부 엑셀 파일을 찾지 못했습니다. 입력 스키마는 요청에 적힌 일자, 생산라인, 품목, 계획수량, 생산수량, 불량수량, 정지시간(분)을 기반으로 했으며, 예시 데이터가 `examples/production_sample.xlsx`에 포함됩니다. 실제 파일의 별칭 열은 자동 정규화하지만, 실제 첨부 데이터로 검증한 것은 아닙니다.

## 폴더 구성

```text
manufacturing_ax/
├── app.py
├── report_engine.py
├── batch.py
├── requirements.txt
├── README.md
├── run_local.bat
├── run_batch.bat
├── input/
├── templates/report_template.docx
├── output/
└── examples/
    ├── production_sample.xlsx
    ├── sample_report.docx
    └── sample_analysis.xlsx
```

## 입력 Excel 형식

첫 번째 워크시트에 아래 열을 둡니다. 순서는 달라도 됩니다. 날짜·수량의 합리적 별칭(예: `날짜`, `라인`, `제품명`, `실적수량`, `정지시간`)도 인식합니다.

| 열 | 형식 | 비고 |
|---|---|---|
| 일자 | 날짜 | Excel 날짜 또는 날짜 문자열 |
| 생산라인 | 문자 | 라인명 |
| 품목 | 문자 | 제품/품목명 |
| 계획수량 | 숫자 | 음수 불가 |
| 생산수량 | 숫자 | 음수 불가 |
| 불량수량 | 숫자 | 음수 불가, 생산수량 이하여야 함 |
| 정지시간(분) | 숫자 | 음수 불가 |

파일 여러 개 업로드/통합을 지원합니다. 잘못된 파일이나 필수 열이 누락된 파일은 검증 결과에 남기고, 분석 가능한 파일은 계속 처리합니다. 결측·유형 오류 및 비정상 행은 분석에서 제외하고, 동일한 실적 행은 중복 제거합니다. 검증 내역은 앱과 Excel 결과에 표시됩니다.

## 설치 및 실행 (Windows)

### 1. Python 설치

Python 3.13을 권장합니다. 설치할 때 **Add Python to PATH**를 선택하세요. 설치 여부는 PowerShell에서 `py -3.13 --version`으로 확인할 수 있습니다. 배치 파일은 3.13이 없으면 설치된 기본 Python을 시도합니다(권장 버전은 3.13).

### 2. 가상환경과 라이브러리

PowerShell에서 프로젝트 폴더로 이동하여 다음을 실행합니다.

```powershell
py -3.13 -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install --upgrade pip
pip install -r requirements.txt
```

PowerShell 실행 정책이 가상환경 활성화를 막으면 `.\.venv\Scripts\python.exe -m pip install -r requirements.txt`처럼 가상환경 Python을 직접 실행할 수 있습니다.

### 3. 웹앱

`run_local.bat`을 더블클릭하거나 아래 명령으로 실행합니다.

```powershell
$env:MANUFACTURING_AX_LOCAL_MODE = "1"
python -m streamlit run app.py
```

브라우저에서 표시된 로컬 주소를 엽니다. 사이드바에서 파일을 업로드하거나, 로컬 모드에서 `input` 폴더(또는 직접 지정한 폴더)를 불러올 수 있습니다. 파일 업로드는 클라우드에서도 동작하며, 클라우드에서는 임의의 서버 폴더 경로를 입력하는 기능을 노출하지 않습니다. 클라우드 결과는 다운로드 버튼으로 받습니다. 로컬 모드에는 `output` 저장 기능이 표시됩니다.

### 4. 폴더 일괄 처리

엑셀 파일을 `input`에 복사하고 `run_batch.bat`을 더블클릭합니다. 결과 Word/Excel 파일은 `output`에 저장됩니다. 명령줄에서도 실행할 수 있습니다.

```powershell
python batch.py
python batch.py --input "C:\data\production" --output "C:\data\reports" --target 100 --defect-limit 2
```

파일명에는 생성 시각이 붙고, 같은 초에 파일명이 겹치더라도 숫자 접미사를 붙여 기존 결과를 덮어쓰지 않습니다.

## 분석 기준

- 생산 달성률 = 선택된 행의 생산수량 합계 / 계획수량 합계 × 100
- 불량률 = 선택된 행의 불량수량 합계 / 생산수량 합계 × 100
- 양품수량 = 생산수량 - 불량수량
- 분모가 0이면 비율은 0%로 표시합니다.
- 그룹별 달성률·불량률도 각 그룹 수량 합계의 비율이며 개별 비율의 평균을 사용하지 않습니다.
- 달성률 목표와 허용 불량률은 대상 데이터를 임의로 줄이는 필터가 아니라 미달/초과 판정 기준입니다. 기간·라인·제품 선택은 KPI, 차트, 분석, 보고서에 함께 반영됩니다.
- 자동 분석은 계산·규칙 기반이며 원인을 단정하지 않습니다. 필요한 경우 현장 기록 추가 확인을 권고합니다.

## Word 양식 및 산출물

`templates/report_template.docx`는 기본 기업 보고서 양식입니다. 자리표시자 `{{REPORT_DATE}}`, `{{PERIOD}}`, `{{OVERVIEW}}`, `{{KPI}}`, `{{KPI_TABLE}}`, `{{CHARTS}}`, `{{LINES}}`, `{{PRODUCTS}}`, `{{CONCERNS}}`, `{{OPINION}}`, `{{ACTIONS}}`에 결과가 채워집니다. 양식의 제목·스타일을 기반으로 표와 시각화 그래프가 추가됩니다. 회사 양식을 사용할 경우 자리표시자를 보존해 교체하면 서식과 레이아웃을 유지하면서 내용을 반영할 수 있습니다.

Excel에는 `종합 요약`, `통합 생산실적`, `생산라인별 분석`, `제품별 분석`, `날짜별 분석`, `이상 항목 및 데이터 검증 결과` 시트가 생성됩니다. 라인/제품의 목표 미달은 노랑, 허용 불량률 초과는 빨강으로 표시합니다.

## GitHub 업로드 및 Streamlit Community Cloud 배포

1. GitHub에서 빈 저장소를 만들고, `.venv`, `.streamlit/secrets.toml`, 실제 생산 데이터와 결과 파일은 올리지 않습니다. `.gitignore`가 가상환경·입력·결과물을 제외합니다.
2. 프로젝트 폴더에서 Git을 초기화하고 파일을 올립니다.

```powershell
git init
git add app.py report_engine.py batch.py requirements.txt README.md run_local.bat run_batch.bat .gitignore templates examples tests input output
git commit -m "Add manufacturing production analysis app"
git branch -M main
git remote add origin https://github.com/<계정>/<저장소>.git
git push -u origin main
```

3. Streamlit Community Cloud에서 **Create app**을 선택하고 GitHub 저장소, 브랜치 `main`, 앱 파일 `app.py`를 지정해 배포합니다.
4. 배포 앱은 업로드 파일을 처리하고 Word/Excel 다운로드를 제공합니다. 클라우드 인스턴스는 임시적이므로 사용자 PC 폴더를 읽거나 결과를 영구 저장하지 않습니다. 로컬 폴더 일괄 처리는 로컬 PC에서만 실행하세요.

## 검증

`python -m unittest discover -s tests -v`로 합계 비율, 0 분모, 여러 파일 병합, 중복/이상 행 제거, 보고서 파일 유효성을 확인합니다. 실제 입력 파일이 제공되지 않아 해당 파일에 대한 열 구조 및 산출물 검증은 아직 수행할 수 없습니다. 배포 환경과 Python 3.13에서의 실제 동작은 별도로 실행하여 확인해야 합니다.
