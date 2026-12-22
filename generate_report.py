"""
일일 체감온도 엑셀 리포트 CLI 생성기 (generate_report.py)
사용법: python generate_report.py --csv sample_heatindex_data.csv --date 2026-12-01 --output report_2026-12-01.xlsx
"""

import argparse
import os
import sys
from report_engine import parse_csv_data, get_available_dates, generate_excel_report

def main():
    parser = argparse.ArgumentParser(description="공장 일일 체감온도 엑셀 리포트 자동 생성기")
    parser.add_argument("--csv", required=True, help="센서 CSV 데이터 파일 경로")
    parser.add_argument("--date", help="보고서 대상 일자 (YYYY-MM-DD). 미지정시 데이터 최신 일자 자동 선택")
    parser.add_argument("--output", help="저장할 엑셀 파일명 (.xlsx)")
    parser.add_argument("--factory", default="금산공장", help="공장명 (기본값: 금산공장)")
    
    args = parser.parse_args()
    
    if not os.path.exists(args.csv):
        print(f"[오류] CSV 파일을 찾을 수 없습니다: {args.csv}", file=sys.stderr)
        sys.exit(1)
        
    print(f"CSV 데이터 파싱 중: {args.csv}...")
    df = parse_csv_data(args.csv)
    print(f"데이터 파싱 완료 (총 {len(df):,}행)")
    
    available_dates = get_available_dates(df)
    if not available_dates:
        print("[오류] 데이터에서 유효한 일자를 추출할 수 없습니다.", file=sys.stderr)
        sys.exit(1)
        
    target_date = args.date
    if not target_date:
        target_date = available_dates[0]
        print(f"일자 미지정: 가장 최근 일자({target_date})로 자동 설정합니다.")
    elif target_date not in available_dates:
        print(f"[경고] 입력한 일자({target_date})가 데이터에 없습니다. 사용 가능한 일자: {available_dates}", file=sys.stderr)
        
    output_filename = args.output
    if not output_filename:
        output_filename = f"[{args.factory}]_일일체감온도_현황_{target_date}.xlsx"
        
    print(f"[{target_date}] 기준 엑셀 리포트 생성 중...")
    excel_bytes = generate_excel_report(df, target_date, factory_name=args.factory)
    
    with open(output_filename, "wb") as f:
        f.write(excel_bytes.getvalue())
        
    print(f"✓ 엑셀 리포트 파일 생성 완료: {os.path.abspath(output_filename)}")

if __name__ == "__main__":
    main()
