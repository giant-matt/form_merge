from openpyxl import load_workbook
from openpyxl.styles import PatternFill

# 워크북 로드
wb = load_workbook('신청서_공모전_테이블형_v4.xlsx')
ws = wb.active

print("=" * 80)
print("신청서_공모전_테이블형_v4.xlsx 구조 분석")
print("=" * 80)

# 행 1~30까지 내용과 배경색 출력
for row in range(1, 31):
    print(f"\n--- 행 {row} ---")
    for col in ['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H']:
        cell = ws[f'{col}{row}']
        value = cell.value

        # 배경색 확인
        fill = cell.fill
        bg_color = "흰색"
        if fill and fill.start_color:
            color_code = fill.start_color.rgb if hasattr(fill.start_color, 'rgb') else None
            if color_code and color_code != '00000000' and color_code != 'FFFFFFFF':
                if 'D9D9D9' in str(color_code) or 'GRAY' in str(color_code).upper():
                    bg_color = "회색"
                elif '4472C4' in str(color_code):
                    bg_color = "파랑"

        if value:
            print(f"  {col}{row}: [{bg_color}] {value}")

print("\n" + "=" * 80)
print("입력 데이터 셀 (흰색 배경) 위치 정리")
print("=" * 80)

# 흰색 배경인 셀 중 값이 있는 셀 찾기
input_cells = []
for row in range(1, 31):
    for col in ['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H']:
        cell = ws[f'{col}{row}']
        fill = cell.fill

        is_white = True
        if fill and fill.start_color:
            color_code = fill.start_color.rgb if hasattr(fill.start_color, 'rgb') else None
            if color_code and color_code != '00000000' and color_code != 'FFFFFFFF':
                is_white = False

        if is_white and cell.value:
            input_cells.append(f'{col}{row}')

print("흰색 배경 셀 위치:")
for cell_ref in input_cells[:20]:  # 처음 20개만 출력
    print(f"  {cell_ref}: {ws[cell_ref].value}")
