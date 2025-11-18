"""
신청서 Excel 파일 구조 확인
"""
from openpyxl import load_workbook

excel_path = r"D:\USER\UOU\RISE 사업_지역혁신인재양성파트-03_현장실습지원센터 - 문서\05_장기현장실습\02_2025학년도 하반기\14_공모전\3_신청서접수\_temp\20210001_홍길동\현장실습공모전_신청서_홍길동.xlsx"

try:
    wb = load_workbook(excel_path)
    ws = wb['신청서']

    print('=' * 80)
    print('학생 정보 테이블 확인 (행 14-20)')
    print('=' * 80)

    # 헤더 확인
    print('\n[헤더 행 - 14행]')
    for col in ['B', 'C', 'D', 'E', 'F', 'G', 'H']:
        cell = ws[f'{col}14']
        print(f'{col}14: {cell.value}')

    # 데이터 행 확인
    print('\n[데이터 행들]')
    for row in range(15, 21):
        print(f'\n--- 행 {row} ---')
        row_data = {}
        for col in ['B', 'C', 'D', 'E', 'F', 'G', 'H']:
            cell = ws[f'{col}{row}']
            value = cell.value if cell.value else ''
            print(f'  {col}{row}: {value}')
            if col == 'B':
                row_data['구분'] = value
            elif col == 'C':
                row_data['성명'] = value

        # 데이터가 있는 행만 표시
        if row_data.get('성명'):
            print(f'  → 구분: "{row_data.get("구분")}", 성명: "{row_data.get("성명")}"')

    wb.close()
    print('\n' + '=' * 80)

except Exception as e:
    print(f'오류: {e}')
    import traceback
    traceback.print_exc()
