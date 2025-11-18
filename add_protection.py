from openpyxl import load_workbook
from openpyxl.styles import Protection

# 워크북 로드
wb = load_workbook('신청서_템플릿_v1.xlsx')
ws = wb.active

# 입력 가능한 셀 목록 (회색 배경 셀들)
input_cells = [
    'C7',   # 학부(과)
    'E7',   # 성명
    'C8',   # 학번
    'E8',   # 학년
    'C9',   # 휴대전화
    'C10',  # 기업명
    'E10',  # 성명
    'C11',  # 직위
    'C12',  # 휴대전화
    'E12',  # E-mail
    'B13',  # 제목
    'B14',  # 주제
    'B15',  # 작품내용
    'B6',   # 참가구분 (체크박스)
]

# 모든 셀을 먼저 잠금 설정
for row in ws.iter_rows():
    for cell in row:
        cell.protection = Protection(locked=True)

# 입력 셀만 잠금 해제
for cell_ref in input_cells:
    ws[cell_ref].protection = Protection(locked=False)

# 시트 보호 설정 (비밀번호 없이)
ws.protection.sheet = True
ws.protection.selectLockedCells = True
ws.protection.selectUnlockedCells = True

# 저장
wb.save('신청서_템플릿_v1_보호.xlsx')
print("셀 보호 기능이 적용된 템플릿이 생성되었습니다: 신청서_템플릿_v1_보호.xlsx")
print("\n입력 가능한 셀:")
for cell in input_cells:
    print(f"  - {cell}")
