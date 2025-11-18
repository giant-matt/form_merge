from openpyxl import load_workbook
import sys
import io

# UTF-8 인코딩
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')

wb = load_workbook('신청서_공모전_테이블형_v4.xlsx')
ws = wb.active

print("=" * 100)
print("전체 시트 내용 출력 (행 1-30)")
print("=" * 100)

for row in range(1, 31):
    print(f"\n행{row:2d}: ", end="")
    for col in ['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H']:
        cell = ws[f'{col}{row}']
        value = str(cell.value) if cell.value else ""

        # 배경색 확인
        fill = cell.fill
        bg = "흰"
        if fill and fill.start_color:
            color = str(fill.start_color.rgb) if hasattr(fill.start_color, 'rgb') else ''
            if 'D9D9D9' in color or 'GRAY' in color.upper():
                bg = "회"
            elif '4472C4' in color:
                bg = "파"

        # 값이 있으면 출력
        if value and value != "None":
            # 너무 긴 값은 줄임
            display_value = value[:20] + "..." if len(value) > 20 else value
            print(f"[{col}{row}:{bg}]{display_value} | ", end="")

print("\n\n" + "=" * 100)
print("흰색 배경 셀만 추출")
print("=" * 100)

white_cells = []
for row in range(1, 31):
    for col in ['B', 'C', 'D', 'E', 'F', 'G', 'H']:
        cell = ws[f'{col}{row}']
        fill = cell.fill

        is_white = True
        if fill and fill.start_color:
            color = str(fill.start_color.rgb) if hasattr(fill.start_color, 'rgb') else '00000000'
            if 'D9D9D9' in color or '4472C4' in color or 'GRAY' in color.upper():
                is_white = False

        if is_white:
            val = str(cell.value)[:30] if cell.value else ""
            if val:
                white_cells.append(f"{col}{row}")
                print(f"{col}{row}: {val}")
