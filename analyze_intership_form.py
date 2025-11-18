"""
intership_contest_form.xlsx 파일 구조 분석
"""
from openpyxl import load_workbook

excel_path = r"D:\PROJECT\projects_window\form_merge\templates\intership_contest_form.xlsx"

try:
    wb = load_workbook(excel_path)

    print('=' * 80)
    print('intership_contest_form.xlsx 구조 분석')
    print('=' * 80)
    print(f'\n시트 목록: {wb.sheetnames}')

    # 첫 번째 시트 분석
    ws = wb.active
    print(f'\n활성 시트: {ws.title}')
    print(f'최대 행: {ws.max_row}, 최대 열: {ws.max_column}')

    # 전체 구조 출력 (1~30행)
    print('\n' + '=' * 80)
    print('전체 구조 (1~30행)')
    print('=' * 80)

    for row in range(1, 31):
        row_data = []
        has_data = False
        for col in ['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H']:
            cell = ws[f'{col}{row}']
            value = str(cell.value) if cell.value else ''
            if value:
                has_data = True
            row_data.append(value[:30])  # 최대 30자

        if has_data:
            # 특수 문자 제거
            row_str = " | ".join(row_data)
            row_str = row_str.encode('cp949', errors='ignore').decode('cp949')
            print(f'행{row:2d}: {row_str}')

    wb.close()
    print('\n' + '=' * 80)

except Exception as e:
    print(f'오류: {e}')
    import traceback
    traceback.print_exc()
