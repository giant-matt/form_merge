from openpyxl import load_workbook
from openpyxl.styles import Protection

# 워크북 로드
wb = load_workbook('신청서_공모전_v2.xlsx')
ws = wb.active

# 입력 가능한 셀 목록 (회색 배경 셀들)
input_cells = [
    'C3',   # 참가구분
    'C4',   # 기업명
    'D6',   # 담당자 성명
    'F6',   # 담당자 부서
    'H6',   # 담당자 직위
    'D7',   # 담당자 휴대전화
    'E7',   # 담당자 휴대전화 (병합)
    'G7',   # 담당자 E-mail
    'H7',   # 담당자 E-mail (병합)
    'D9',   # 신청자 성명
    'F9',   # 신청자 학부(과)
    'H9',   # 신청자 학번
    'D10',  # 신청자 학년
    'F10',  # 신청자 휴대전화
    'H10',  # 신청자 E-mail
    'C12',  # 제목
    'C13',  # 주제
    'C14',  # 작품내용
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
wb.save('신청서_공모전_v2_보호.xlsx')
print("셀 보호 기능이 적용된 템플릿이 생성되었습니다: 신청서_공모전_v2_보호.xlsx")
print("\n입력 가능한 셀:")
for cell in input_cells:
    print(f"  - {cell}")
