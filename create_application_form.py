from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

# 워크북 생성
wb = Workbook()
ws = wb.active
ws.title = "신청서"

# 열 너비 설정
ws.column_dimensions['A'].width = 3
ws.column_dimensions['B'].width = 15
ws.column_dimensions['C'].width = 15
ws.column_dimensions['D'].width = 12
ws.column_dimensions['E'].width = 15
ws.column_dimensions['F'].width = 12
ws.column_dimensions['G'].width = 15
ws.column_dimensions['H'].width = 15

# 스타일 정의
header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
label_fill = PatternFill(start_color="D9D9D9", end_color="D9D9D9", fill_type="solid")
input_fill = PatternFill(start_color="E7E6E6", end_color="E7E6E6", fill_type="solid")

title_font = Font(name="맑은 고딕", size=16, bold=True)
header_font = Font(name="맑은 고딕", size=12, bold=True, color="FFFFFF")
label_font = Font(name="맑은 고딕", size=11, bold=True)
normal_font = Font(name="맑은 고딕", size=10)

thin_border = Border(
    left=Side(style='thin'),
    right=Side(style='thin'),
    top=Side(style='thin'),
    bottom=Side(style='thin')
)

center_align = Alignment(horizontal='center', vertical='center')
left_align = Alignment(horizontal='left', vertical='center')
top_left_align = Alignment(horizontal='left', vertical='top', wrap_text=True)

# 제목
ws['B1'] = '2025학년도 하반기 현장실습 공모전 참가 신청서'
ws['B1'].font = title_font
ws['B1'].alignment = center_align
ws.merge_cells('B1:H1')
ws.row_dimensions[1].height = 25

# 빈 줄
ws.row_dimensions[2].height = 5

# 참가구분
ws['B3'] = '참가구분'
ws['B3'].font = label_font
ws['B3'].fill = label_fill
ws['B3'].alignment = center_align
ws['B3'].border = thin_border

ws['C3'] = '문제해결능력부문(Challenge), 스토리텔링부문(Create), 수기작성부문(Communicative) 을 라디오 버튼으로 선택'
ws['C3'].font = normal_font
ws['C3'].fill = input_fill  # 입력 셀
ws['C3'].alignment = left_align
ws['C3'].border = thin_border
ws.merge_cells('C3:H3')
ws.row_dimensions[3].height = 30

# 현장실습 기업명
ws['B4'] = '현장실습 기업명'
ws['B4'].font = label_font
ws['B4'].fill = label_fill
ws['B4'].alignment = center_align
ws['B4'].border = thin_border

ws['C4'].fill = input_fill  # 입력 셀
ws['C4'].border = thin_border
ws.merge_cells('C4:H4')
ws.row_dimensions[4].height = 20

# 빈 줄
ws.row_dimensions[5].height = 5

# 현장교육담당자
ws['B6'] = '현장교육담당자'
ws['B6'].font = label_font
ws['B6'].fill = label_fill
ws['B6'].alignment = center_align
ws['B6'].border = thin_border
ws.merge_cells('B6:B7')

# 현장교육담당자 - 행1: 성명/부서/직위
ws['C6'] = '성명'
ws['C6'].font = label_font
ws['C6'].alignment = center_align
ws['C6'].border = thin_border

ws['D6'].fill = input_fill  # 입력 셀
ws['D6'].border = thin_border

ws['E6'] = '부서'
ws['E6'].font = label_font
ws['E6'].alignment = center_align
ws['E6'].border = thin_border

ws['F6'].fill = input_fill  # 입력 셀
ws['F6'].border = thin_border

ws['G6'] = '직위'
ws['G6'].font = label_font
ws['G6'].alignment = center_align
ws['G6'].border = thin_border

ws['H6'].fill = input_fill  # 입력 셀
ws['H6'].border = thin_border

# 현장교육담당자 - 행2: 휴대전화/E-mail
ws['C7'] = '휴대전화'
ws['C7'].font = label_font
ws['C7'].alignment = center_align
ws['C7'].border = thin_border

ws['D7'].fill = input_fill  # 입력 셀
ws['D7'].border = thin_border
ws.merge_cells('D7:E7')

ws['F7'] = 'E-mail'
ws['F7'].font = label_font
ws['F7'].alignment = center_align
ws['F7'].border = thin_border

ws['G7'].fill = input_fill  # 입력 셀
ws['G7'].border = thin_border
ws.merge_cells('G7:H7')

# 빈 줄
ws.row_dimensions[8].height = 5

# 신청자
ws['B9'] = '신청자'
ws['B9'].font = label_font
ws['B9'].fill = label_fill
ws['B9'].alignment = center_align
ws['B9'].border = thin_border
ws.merge_cells('B9:B10')

# 신청자 - 행1: 성명/학부(과)/학번
ws['C9'] = '성명'
ws['C9'].font = label_font
ws['C9'].alignment = center_align
ws['C9'].border = thin_border

ws['D9'].fill = input_fill  # 입력 셀
ws['D9'].border = thin_border

ws['E9'] = '학부(과)'
ws['E9'].font = label_font
ws['E9'].alignment = center_align
ws['E9'].border = thin_border

ws['F9'].fill = input_fill  # 입력 셀
ws['F9'].border = thin_border

ws['G9'] = '학번'
ws['G9'].font = label_font
ws['G9'].alignment = center_align
ws['G9'].border = thin_border

ws['H9'].fill = input_fill  # 입력 셀
ws['H9'].border = thin_border

# 신청자 - 행2: 학년/휴대전화/E-mail
ws['C10'] = '학년'
ws['C10'].font = label_font
ws['C10'].alignment = center_align
ws['C10'].border = thin_border

ws['D10'].fill = input_fill  # 입력 셀
ws['D10'].border = thin_border

ws['E10'] = '휴대전화'
ws['E10'].font = label_font
ws['E10'].alignment = center_align
ws['E10'].border = thin_border

ws['F10'].fill = input_fill  # 입력 셀
ws['F10'].border = thin_border

ws['G10'] = 'E-mail'
ws['G10'].font = label_font
ws['G10'].alignment = center_align
ws['G10'].border = thin_border

ws['H10'].fill = input_fill  # 입력 셀
ws['H10'].border = thin_border

# 빈 줄
ws.row_dimensions[11].height = 5

# 제목
ws['B12'] = '제목'
ws['B12'].font = label_font
ws['B12'].fill = label_fill
ws['B12'].alignment = center_align
ws['B12'].border = thin_border

ws['C12'].fill = input_fill  # 입력 셀
ws['C12'].border = thin_border
ws.merge_cells('C12:H12')
ws.row_dimensions[12].height = 20

# 주제
ws['B13'] = '주제'
ws['B13'].font = label_font
ws['B13'].fill = label_fill
ws['B13'].alignment = center_align
ws['B13'].border = thin_border

ws['C13'].fill = input_fill  # 입력 셀
ws['C13'].border = thin_border
ws.merge_cells('C13:H13')
ws.row_dimensions[13].height = 20

# 작품내용
ws['B14'] = '작품내용'
ws['B14'].font = label_font
ws['B14'].fill = label_fill
ws['B14'].alignment = Alignment(horizontal='center', vertical='top')
ws['B14'].border = thin_border

content_guide = """※ 회색 글씨는 삭제 후 작성바랍니다. (전체 10줄 이상 작성하시면 충분합니다.)

- 문제해결 사례 위주로 작성
• 목적:
• 주요내용:
(해결사례, 운영지례 등 구체적으로 작성)
• 추진방법:

• 결과
- 정량적 성과: (예산절감, 근무시간 단축 등 숫자로 나타낼 수 있는 성과)
- 정성적 성과: (전공지식 활용한 실무능력 향상 등 개인 및 단체의 발전에 대한 성과)

※ Communicative(수기작성부문) 선택 시, 이 칸에 상세 답변 작성 (500자×질문수)"""

ws['C14'] = content_guide
ws['C14'].font = Font(name="맑은 고딕", size=9, color="808080")
ws['C14'].fill = input_fill  # 입력 셀
ws['C14'].alignment = top_left_align
ws['C14'].border = thin_border
ws.merge_cells('C14:H14')
ws.row_dimensions[14].height = 200

# 빈 줄
ws.row_dimensions[15].height = 5

# 제출자료 안내
ws['B16'] = '제출자료'
ws['B16'].font = label_font
ws['B16'].fill = label_fill
ws['B16'].alignment = Alignment(horizontal='center', vertical='top')
ws['B16'].border = thin_border

submit_info = """① 참가신청서 1부 ② 서약서 1부 ③ 개인정보 제공 및 수집·이용 동의서 1인 1부
④ 공모전 작품 1종

- Challenge: 상세 PPT 파일 별도 첨부 (20페이지 이상)
- Create: 영상 파일 별도 첨부 (5분 내외 ±1분)
- Communicative: 위 '작품내용'란에 상세 작성 (500자×질문수)"""

ws['C16'] = submit_info
ws['C16'].font = Font(name="맑은 고딕", size=9)
ws['C16'].alignment = top_left_align
ws['C16'].border = thin_border
ws.merge_cells('C16:H16')
ws.row_dimensions[16].height = 70

# 하단 안내문
ws.row_dimensions[17].height = 5

ws['B18'] = '위 학생 및 기업에서는 울산대학교에서 시행하는 현장실습 공모전에 참가 신청 및 추진합니다.'
ws['B18'].font = normal_font
ws['B18'].alignment = center_align
ws.merge_cells('B18:H18')
ws.row_dimensions[18].height = 20

# 날짜
ws['B20'] = '2025.     .     .'
ws['B20'].font = normal_font
ws['B20'].alignment = center_align
ws.merge_cells('B20:H20')

# 서명
ws['E22'] = '신청자:'
ws['E22'].font = normal_font
ws['E22'].alignment = Alignment(horizontal='right', vertical='center')

ws['F22'] = '                    (인)'
ws['F22'].font = normal_font
ws['F22'].alignment = left_align
ws.merge_cells('F22:H22')

# 파일 저장
wb.save('신청서_공모전_v2.xlsx')
print("신청서 템플릿이 생성되었습니다: 신청서_공모전_v2.xlsx")
print("\n[데이터 추출용 고정 셀 위치]")
print("참가구분: C3")
print("기업명: C4")
print("담당자 성명: D6, 부서: F6, 직위: H6")
print("담당자 휴대전화: D7, E-mail: G7")
print("신청자 성명: D9, 학부(과): F9, 학번: H9")
print("신청자 학년: D10, 휴대전화: F10, E-mail: H10")
print("제목: C12")
print("주제: C13")
print("작품내용: C14")
