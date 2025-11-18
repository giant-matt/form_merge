"""
Desktop에 있는 샘플 엑셀 파일 내용 확인
"""

from openpyxl import load_workbook
import os

# Desktop 샘플 파일
sample_file = r"C:\Users\UOU\Desktop\신청서_문제해결능력부문_20210001_홍길동.xlsx"

if os.path.exists(sample_file):
    wb = load_workbook(sample_file)
    ws = wb['신청서']

    print("=" * 80)
    print("샘플 Excel 파일 내용 분석")
    print("=" * 80)
    print()

    # 기본 정보
    print("[기본 정보]")
    print(f"대상 시기 (C3): {ws['C3'].value}")
    print(f"실습 유형 (C4): {ws['C4'].value}")
    print(f"참여 부문 (C5): {ws['C5'].value}")
    print(f"제목 (B7): {ws['B7'].value}")
    print(f"주제 (B8): {ws['B8'].value}")
    print(f"기업명 (B9): {ws['B9'].value}")
    print()

    # 담당자 정보
    print("[현장교육담당자]")
    print(f"성명 (C11): {ws['C11'].value}")
    print(f"부서 (D11): {ws['D11'].value}")
    print(f"직위 (E11): {ws['E11'].value}")
    print(f"휴대전화 (F11): {ws['F11'].value}")
    print(f"이메일 (H11): {ws['H11'].value}")
    print()

    # 대표 학생 정보
    print("[대표 학생]")
    print(f"성명 (C15): {ws['C15'].value}")
    print(f"학부과 (D15): {ws['D15'].value}")
    print(f"학번 (E15): {ws['E15'].value}")
    print(f"학년 (F15): {ws['F15'].value}")
    print(f"휴대전화 (G15): {ws['G15'].value}")
    print(f"이메일 (H15): {ws['H15'].value}")
    print()

    # 팀원 정보 (있으면)
    print("[팀원 정보]")
    for row in range(16, 25):  # 16~24행
        name = ws[f'C{row}'].value
        if name:
            print(f"팀원 {row-15}:")
            print(f"  성명 (C{row}): {ws[f'C{row}'].value}")
            print(f"  학부과 (D{row}): {ws[f'D{row}'].value}")
            print(f"  학번 (E{row}): {ws[f'E{row}'].value}")
            print(f"  학년 (F{row}): {ws[f'F{row}'].value}")
            print(f"  휴대전화 (G{row}): {ws[f'G{row}'].value}")
            print(f"  이메일 (H{row}): {ws[f'H{row}'].value}")

    print()
    print("=" * 80)
else:
    print("샘플 파일을 찾을 수 없습니다.")
