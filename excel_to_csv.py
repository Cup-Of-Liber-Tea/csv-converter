
import pandas as pd
import sys
import datetime

def excel_to_csv(excel_file, csv_file):
    try:
        df = pd.read_excel(excel_file)
        df.to_csv(csv_file, index=False, encoding='utf-8')
        print(f"'{excel_file}'이(가) 성공적으로 '{csv_file}'(으)로 변환되었습니다.")
    except FileNotFoundError:
        print(f"오류: 파일을 찾을 수 없습니다. 경로를 확인해주세요: {excel_file}")
    except Exception as e:
        print(f"오류 발생: {e}")

if __name__ == "__main__":
    if len(sys.argv) != 2:
        print("사용법: python excel_to_csv.py <입력_엑셀_파일.xlsx>")
        sys.exit(1)

    input_excel_file = sys.argv[1]
    
    # 현재 날짜와 시간을 기반으로 출력 CSV 파일 이름 생성
    timestamp = datetime.datetime.now().strftime("%y%m%d-%H%M%S")
    output_csv_file = f"output-{timestamp}.csv"

    excel_to_csv(input_excel_file, output_csv_file)
