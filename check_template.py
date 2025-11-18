"""
템플릿 파일 구조 확인
"""

from openpyxl import load_workbook
import os

# 템플릿 파일
template_file = r"D:\USER\OneDrive - UOU\01_개인\Claude AI\projects_window\form_merge\templates\현장실습공모전 신청서 양식.xlsx"

if os.path.exists(template_file):
    wb = load_workbook(template_file)
    ws = wb['신청서']

    print("=" * 80)
    print("템플릿 Excel 파일 구조 분석")
    print("=" * 80)
    print()

    # 기본 정보 영역
    print("[기본 정보 영역]")
    for row in range(1, 10):
        for col in ['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H']:
            cell = ws[f'{col}{row}']
            if cell.value:
                print(f"{col}{row}: {cell.value}")
    print()

    # 담당자 영역
    print("[담당자 정보 영역 (행10~13)]")
    for row in range(10, 14):
        for col in ['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H']:
            cell = ws[f'{col}{row}']
            if cell.value:
                print(f"{col}{row}: {cell.value}")
    print()

    # 학생 정보 영역
    print("[학생 정보 영역 (행14~16)]")
    for row in range(14, 17):
        for col in ['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H']:
            cell = ws[f'{col}{row}']
            if cell.value:
                print(f"{col}{row}: {cell.value}")

    print()
    print("=" * 80)
else:
    print("템플릿 파일을 찾을 수 없습니다.")
