from __future__ import annotations

import argparse
from pathlib import Path
import sys

from report_engine import DataLoadError, analyze, build_excel, build_word, load_sources, save_bytes_without_overwrite


ROOT = Path(__file__).resolve().parent


def run_batch(input_dir: Path, output_dir: Path, target: float = 100.0, defect_limit: float = 2.0) -> tuple[Path, Path]:
    if not input_dir.is_dir():
        raise FileNotFoundError(f"입력 폴더를 찾을 수 없습니다: {input_dir}")
    files = sorted(
        path for path in input_dir.iterdir()
        if path.is_file() and path.suffix.lower() in {".xlsx", ".xlsm", ".xls"} and not path.name.startswith("~$")
    )
    if not files:
        raise DataLoadError(f"입력 폴더에 처리할 엑셀 파일이 없습니다: {input_dir}")
    print(f"입력 폴더: {input_dir}")
    print(f"발견한 파일: {len(files)}개")
    for path in files:
        print(f"  - {path.name}")
    sources = [(path.name, path.read_bytes()) for path in files]
    data, issues, loaded = load_sources(sources)
    if not loaded:
        raise DataLoadError("유효한 생산실적 파일이 없습니다.")
    if data.empty:
        raise DataLoadError("유효한 생산실적 데이터 행이 없습니다. 검증 오류를 확인하고 원본 파일을 수정하세요.")
    result = analyze(data, target, defect_limit)
    word = build_word(result, issues, ROOT / "templates" / "report_template.docx")
    excel = build_excel(result, issues)
    word_path = save_bytes_without_overwrite(output_dir, "생산실적_분석보고서", ".docx", word)
    excel_path = save_bytes_without_overwrite(output_dir, "생산실적_분석자료", ".xlsx", excel)
    print(f"정상 분석 행: {len(data):,}건")
    print(f"검증 오류/주의: {len(issues):,}건")
    print(f"달성률: {result['totals']['달성률(%)']:.2f}% | 불량률: {result['totals']['불량률(%)']:.2f}%")
    print(f"Word 보고서: {word_path}")
    print(f"Excel 분석 자료: {excel_path}")
    if not issues.empty:
        print("주의: 이상 항목은 Excel의 '이상 항목 및 데이터 검증 결과' 시트를 확인하세요.")
    return word_path, excel_path


def main() -> int:
    parser = argparse.ArgumentParser(description="생산실적 폴더 일괄 분석")
    parser.add_argument("--input", type=Path, default=ROOT / "input", help="엑셀 입력 폴더")
    parser.add_argument("--output", type=Path, default=ROOT / "output", help="결과 저장 폴더")
    parser.add_argument("--target", type=float, default=100.0, help="달성률 목표 기준(%)")
    parser.add_argument("--defect-limit", type=float, default=2.0, help="허용 불량률 기준(%)")
    args = parser.parse_args()
    try:
        run_batch(args.input, args.output, args.target, args.defect_limit)
        return 0
    except (DataLoadError, FileNotFoundError, PermissionError, OSError) as exc:
        print(f"처리 실패: {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
