from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

# 워크북 생성
wb = Workbook()
ws = wb.active
ws.title = "신청서"

# 열 너비 설정
ws.column_dimensions['A'].width = 12
ws.column_dimensions['B'].width = 15
ws.column_dimensions['C'].width = 12
ws.column_dimensions['D'].width = 15
ws.column_dimensions['E'].width = 15

# 스타일 정의
header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
header_font = Font(name="맑은 고딕", size=14, bold=True, color="FFFFFF")
title_font = Font(name="맑은 고딕", size=16, bold=True)
label_font = Font(name="맑은 고딕", size=11, bold=True)
normal_font = Font(name="맑은 고딕", size=10)
input_fill = PatternFill(start_color="E7E6E6", end_color="E7E6E6", fill_type="solid")

thin_border = Border(
    left=Side(style='thin'),
    right=Side(style='thin'),
    top=Side(style='thin'),
    bottom=Side(style='thin')
)

# 제목 (첨부1)
ws['A1'] = '첨부1'
ws['A1'].font = Font(name="맑은 고딕", size=11, bold=True, color="FFFFFF")
ws['A1'].fill = header_fill
ws['A1'].alignment = Alignment(horizontal='center', vertical='center')
ws.merge_cells('A1:B1')

ws['C1'] = '2025학년도 하반기 현장실습 공모전 참가신청서'
ws['C1'].font = title_font
ws['C1'].alignment = Alignment(horizontal='center', vertical='center')
ws.merge_cells('C1:E1')
ws.row_dimensions[1].height = 25

# 부제목
ws['A3'] = '『2025-하반기 현장실습 공모전』'
ws['A3'].font = Font(name="맑은 고딕", size=12, bold=True)
ws['A3'].alignment = Alignment(horizontal='center', vertical='center')
ws.merge_cells('A3:E3')
ws.row_dimensions[3].height = 20

ws['A4'] = 'Challenge 부문 참가 신청서'
ws['A4'].font = label_font
ws['A4'].alignment = Alignment(horizontal='center', vertical='center')
ws.merge_cells('A4:E4')
ws.row_dimensions[4].height = 20

# 참가구분
ws['A6'] = '참가구분'
ws['A6'].font = label_font
ws['A6'].fill = PatternFill(start_color="D9D9D9", end_color="D9D9D9", fill_type="solid")
ws['A6'].alignment = Alignment(horizontal='center', vertical='center')
ws['A6'].border = thin_border

ws['B6'] = '☐ Challenge 부문    ☐ 창기현장실습    ☐ 해외현장실습'
ws['B6'].font = normal_font
ws['B6'].alignment = Alignment(horizontal='left', vertical='center')
ws['B6'].border = thin_border
ws.merge_cells('B6:E6')

# 신청자 정보
ws['A7'] = '신청자'
ws['A7'].font = label_font
ws['A7'].fill = PatternFill(start_color="D9D9D9", end_color="D9D9D9", fill_type="solid")
ws['A7'].alignment = Alignment(horizontal='center', vertical='center')
ws['A7'].border = thin_border
ws.row_dimensions[7].height = 20

# 신청자 - 학부(과) / 성명
ws['B7'] = '학부(과)'
ws['B7'].font = label_font
ws['B7'].alignment = Alignment(horizontal='center', vertical='center')
ws['B7'].border = thin_border

ws['C7'].fill = input_fill  # 입력 셀 C7
ws['C7'].border = thin_border

ws['D7'] = '성명'
ws['D7'].font = label_font
ws['D7'].alignment = Alignment(horizontal='center', vertical='center')
ws['D7'].border = thin_border

ws['E7'].fill = input_fill  # 입력 셀 E7
ws['E7'].border = thin_border

# 신청자 - 학번 / 학년 / 휴대전화
ws['B8'] = '학번'
ws['B8'].font = label_font
ws['B8'].alignment = Alignment(horizontal='center', vertical='center')
ws['B8'].border = thin_border

ws['C8'].fill = input_fill  # 입력 셀 C8
ws['C8'].border = thin_border

ws['D8'] = '학년'
ws['D8'].font = label_font
ws['D8'].alignment = Alignment(horizontal='center', vertical='center')
ws['D8'].border = thin_border

ws['E8'].fill = input_fill  # 입력 셀 E8
ws['E8'].border = thin_border

ws['B9'] = '휴대전화'
ws['B9'].font = label_font
ws['B9'].alignment = Alignment(horizontal='center', vertical='center')
ws['B9'].border = thin_border

ws['C9'].fill = input_fill  # 입력 셀 C9
ws['C9'].border = thin_border
ws.merge_cells('C9:E9')

# 기업멘토
ws['A10'] = '기업멘토'
ws['A10'].font = label_font
ws['A10'].fill = PatternFill(start_color="D9D9D9", end_color="D9D9D9", fill_type="solid")
ws['A10'].alignment = Alignment(horizontal='center', vertical='center')
ws['A10'].border = thin_border
ws.row_dimensions[10].height = 20

# 기업멘토 - 기업명 / 성명
ws['B10'] = '기업명'
ws['B10'].font = label_font
ws['B10'].alignment = Alignment(horizontal='center', vertical='center')
ws['B10'].border = thin_border

ws['C10'].fill = input_fill  # 입력 셀 C10
ws['C10'].border = thin_border

ws['D10'] = '성명'
ws['D10'].font = label_font
ws['D10'].alignment = Alignment(horizontal='center', vertical='center')
ws['D10'].border = thin_border

ws['E10'].fill = input_fill  # 입력 셀 E10
ws['E10'].border = thin_border

# 기업멘토 - 직위
ws['B11'] = '직위'
ws['B11'].font = label_font
ws['B11'].alignment = Alignment(horizontal='center', vertical='center')
ws['B11'].border = thin_border

ws['C11'].fill = input_fill  # 입력 셀 C11
ws['C11'].border = thin_border
ws.merge_cells('C11:E11')

# 기업멘토 - 휴대전화 / E-mail
ws['B12'] = '휴대전화'
ws['B12'].font = label_font
ws['B12'].alignment = Alignment(horizontal='center', vertical='center')
ws['B12'].border = thin_border

ws['C12'].fill = input_fill  # 입력 셀 C12
ws['C12'].border = thin_border

ws['D12'] = 'E-mail'
ws['D12'].font = label_font
ws['D12'].alignment = Alignment(horizontal='center', vertical='center')
ws['D12'].border = thin_border

ws['E12'].fill = input_fill  # 입력 셀 E12
ws['E12'].border = thin_border

# 제목
ws['A13'] = '제목'
ws['A13'].font = label_font
ws['A13'].fill = PatternFill(start_color="D9D9D9", end_color="D9D9D9", fill_type="solid")
ws['A13'].alignment = Alignment(horizontal='center', vertical='center')
ws['A13'].border = thin_border

ws['B13'].fill = input_fill  # 입력 셀 B13
ws['B13'].border = thin_border
ws.merge_cells('B13:E13')

# 주제
ws['A14'] = '주제'
ws['A14'].font = label_font
ws['A14'].fill = PatternFill(start_color="D9D9D9", end_color="D9D9D9", fill_type="solid")
ws['A14'].alignment = Alignment(horizontal='center', vertical='center')
ws['A14'].border = thin_border

ws['B14'].fill = input_fill  # 입력 셀 B14
ws['B14'].border = thin_border
ws.merge_cells('B14:E14')

# 작품내용 섹션
ws['A15'] = '작품내용'
ws['A15'].font = label_font
ws['A15'].fill = PatternFill(start_color="D9D9D9", end_color="D9D9D9", fill_type="solid")
ws['A15'].alignment = Alignment(horizontal='center', vertical='top')
ws['A15'].border = thin_border
ws.merge_cells('A15:A20')

# 작품내용 상세
content_text = """※ 회색 글씨는 삭제 후 작성바랍니다. (전체 10줄 이상 작성하시면 충분합니다.)

- 문제해결 사례 위주로 작성
• 목적:
• 주요내용:
(해결사례, 운영지례 등 구체적으로 작성)
• 추진방법:

• 결과
- 정량적 성과: (예산절감, 근무시간 단축 등 숫자로 나타낼 수 있는 성과)
- 정성적 성과: (전공지식 활용한 실무능력 향상 등 개인 및 단체의 발전에 대한 성과)"""

ws['B15'] = content_text
ws['B15'].font = Font(name="맑은 고딕", size=9, color="808080")
ws['B15'].alignment = Alignment(horizontal='left', vertical='top', wrap_text=True)
ws['B15'].border = thin_border
ws.merge_cells('B15:E20')
ws.row_dimensions[15].height = 150

# 제출자료
ws['A21'] = '제출자료'
ws['A21'].font = label_font
ws['A21'].fill = PatternFill(start_color="D9D9D9", end_color="D9D9D9", fill_type="solid")
ws['A21'].alignment = Alignment(horizontal='center', vertical='top')
ws['A21'].border = thin_border

submit_text = """① 참가신청서 1부 ② 서약서 1부 ③ 개인정보 제공 및 수집·이용 동의서 1인 1부
④ 공모전 작품 1종"""

ws['B21'] = submit_text
ws['B21'].font = normal_font
ws['B21'].alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)
ws['B21'].border = thin_border
ws.merge_cells('B21:E21')
ws.row_dimensions[21].height = 30

# 하단 안내문
ws['A23'] = '위 학생 및 기업에서는 울산대학교에서 시행하는 현장실습 공모전에 참가 신청 및 추진합니다.'
ws['A23'].font = normal_font
ws['A23'].alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)
ws.merge_cells('A23:E23')

# 날짜 및 서명
ws['A25'] = '2025.     .     .'
ws['A25'].font = normal_font
ws['A25'].alignment = Alignment(horizontal='center', vertical='center')
ws.merge_cells('A25:E25')

ws['C27'] = '신청자:'
ws['C27'].font = normal_font
ws['C27'].alignment = Alignment(horizontal='right', vertical='center')

ws['D27'] = '                    (인)'
ws['D27'].font = normal_font
ws['D27'].alignment = Alignment(horizontal='left', vertical='center')
ws.merge_cells('D27:E27')

# 셀 병합 및 높이 조정
ws.merge_cells('A7:A9')

ws.merge_cells('A10:A12')

# 파일 저장
wb.save('신청서_템플릿_v1.xlsx')
print("신청서 템플릿이 생성되었습니다: 신청서_템플릿_v1.xlsx")
