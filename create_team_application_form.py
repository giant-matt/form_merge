from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation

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
input_fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")

title_font = Font(name="맑은 고딕", size=16, bold=True)
header_font = Font(name="맑은 고딕", size=12, bold=True, color="FFFFFF")
label_font = Font(name="맑은 고딕", size=11, bold=True)
normal_font = Font(name="맑은 고딕", size=10)
guide_font = Font(name="맑은 고딕", size=9, color="808080")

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

ws.row_dimensions[2].height = 5

# 참가구분
ws['B3'] = '참가구분'
ws['B3'].font = label_font
ws['B3'].fill = label_fill
ws['B3'].alignment = center_align
ws['B3'].border = thin_border

ws['C3'] = '문제해결능력부문(Challenge), 스토리텔링부문(Create), 수기작성부문(Communicative) 을 라디오 버튼으로 선택'
ws['C3'].font = normal_font
ws['C3'].fill = input_fill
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

ws['C4'].fill = input_fill
ws['C4'].border = thin_border
ws.merge_cells('C4:H4')
ws.row_dimensions[4].height = 20

ws.row_dimensions[5].height = 5

# 현장교육담당자
ws['B6'] = '현장교육담당자'
ws['B6'].font = label_font
ws['B6'].fill = label_fill
ws['B6'].alignment = center_align
ws['B6'].border = thin_border
ws.merge_cells('B6:B7')

# 담당자 - 행1: 성명/부서/직위
ws['C6'] = '성명'
ws['C6'].font = label_font
ws['C6'].fill = label_fill
ws['C6'].alignment = center_align
ws['C6'].border = thin_border

ws['D6'].fill = input_fill
ws['D6'].border = thin_border

ws['E6'] = '부서'
ws['E6'].font = label_font
ws['E6'].fill = label_fill
ws['E6'].alignment = center_align
ws['E6'].border = thin_border

ws['F6'].fill = input_fill
ws['F6'].border = thin_border

ws['G6'] = '직위'
ws['G6'].font = label_font
ws['G6'].fill = label_fill
ws['G6'].alignment = center_align
ws['G6'].border = thin_border

ws['H6'].fill = input_fill
ws['H6'].border = thin_border

# 담당자 - 행2: 휴대전화/E-mail
ws['C7'] = '휴대전화'
ws['C7'].font = label_font
ws['C7'].fill = label_fill
ws['C7'].alignment = center_align
ws['C7'].border = thin_border

ws['D7'].fill = input_fill
ws['D7'].border = thin_border
ws.merge_cells('D7:E7')

ws['F7'] = 'E-mail'
ws['F7'].font = label_font
ws['F7'].fill = label_fill
ws['F7'].alignment = center_align
ws['F7'].border = thin_border

ws['G7'].fill = input_fill
ws['G7'].border = thin_border
ws.merge_cells('G7:H7')

ws.row_dimensions[8].height = 5

# 신청자 섹션 생성 함수
def create_member_section(start_row, member_type):
    """
    member_type: '대표신청자', '팀원1', '팀원2', '팀원3'
    """
    # 신청자 구분 레이블
    ws[f'B{start_row}'] = member_type
    ws[f'B{start_row}'].font = label_font
    ws[f'B{start_row}'].fill = label_fill
    ws[f'B{start_row}'].alignment = center_align
    ws[f'B{start_row}'].border = thin_border
    ws.merge_cells(f'B{start_row}:B{start_row+1}')

    # 행1: 성명/학부(과)/학번
    ws[f'C{start_row}'] = '성명'
    ws[f'C{start_row}'].font = label_font
    ws[f'C{start_row}'].fill = label_fill
    ws[f'C{start_row}'].alignment = center_align
    ws[f'C{start_row}'].border = thin_border

    ws[f'D{start_row}'].fill = input_fill
    ws[f'D{start_row}'].border = thin_border

    ws[f'E{start_row}'] = '학부(과)'
    ws[f'E{start_row}'].font = label_font
    ws[f'E{start_row}'].fill = label_fill
    ws[f'E{start_row}'].alignment = center_align
    ws[f'E{start_row}'].border = thin_border

    ws[f'F{start_row}'].fill = input_fill
    ws[f'F{start_row}'].border = thin_border

    ws[f'G{start_row}'] = '학번'
    ws[f'G{start_row}'].font = label_font
    ws[f'G{start_row}'].fill = label_fill
    ws[f'G{start_row}'].alignment = center_align
    ws[f'G{start_row}'].border = thin_border

    ws[f'H{start_row}'].fill = input_fill
    ws[f'H{start_row}'].border = thin_border

    # 행2: 학년/휴대전화/E-mail
    ws[f'C{start_row+1}'] = '학년'
    ws[f'C{start_row+1}'].font = label_font
    ws[f'C{start_row+1}'].fill = label_fill
    ws[f'C{start_row+1}'].alignment = center_align
    ws[f'C{start_row+1}'].border = thin_border

    ws[f'D{start_row+1}'].fill = input_fill
    ws[f'D{start_row+1}'].border = thin_border

    ws[f'E{start_row+1}'] = '휴대전화'
    ws[f'E{start_row+1}'].font = label_font
    ws[f'E{start_row+1}'].fill = label_fill
    ws[f'E{start_row+1}'].alignment = center_align
    ws[f'E{start_row+1}'].border = thin_border

    ws[f'F{start_row+1}'].fill = input_fill
    ws[f'F{start_row+1}'].border = thin_border

    ws[f'G{start_row+1}'] = 'E-mail'
    ws[f'G{start_row+1}'].font = label_font
    ws[f'G{start_row+1}'].fill = label_fill
    ws[f'G{start_row+1}'].alignment = center_align
    ws[f'G{start_row+1}'].border = thin_border

    ws[f'H{start_row+1}'].fill = input_fill
    ws[f'H{start_row+1}'].border = thin_border

# 대표신청자 (필수)
create_member_section(9, '대표신청자')

# 팀원1 (선택)
create_member_section(11, '팀원1 (선택)')

# 팀원2 (선택)
create_member_section(13, '팀원2 (선택)')

# 팀원3 (선택)
create_member_section(15, '팀원3 (선택)')

ws.row_dimensions[17].height = 5

# 제목
ws['B18'] = '제목'
ws['B18'].font = label_font
ws['B18'].fill = label_fill
ws['B18'].alignment = center_align
ws['B18'].border = thin_border

ws['C18'].fill = input_fill
ws['C18'].border = thin_border
ws.merge_cells('C18:H18')
ws.row_dimensions[18].height = 20

# 주제
ws['B19'] = '주제'
ws['B19'].font = label_font
ws['B19'].fill = label_fill
ws['B19'].alignment = center_align
ws['B19'].border = thin_border

ws['C19'].fill = input_fill
ws['C19'].border = thin_border
ws.merge_cells('C19:H19')
ws.row_dimensions[19].height = 20

# 작품내용
ws['B20'] = '작품내용'
ws['B20'].font = label_font
ws['B20'].fill = label_fill
ws['B20'].alignment = Alignment(horizontal='center', vertical='top')
ws['B20'].border = thin_border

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

ws['C20'] = content_guide
ws['C20'].font = guide_font
ws['C20'].fill = input_fill
ws['C20'].alignment = top_left_align
ws['C20'].border = thin_border
ws.merge_cells('C20:H20')
ws.row_dimensions[20].height = 200

ws.row_dimensions[21].height = 5

# 제출자료 안내
ws['B22'] = '제출자료'
ws['B22'].font = label_font
ws['B22'].fill = label_fill
ws['B22'].alignment = Alignment(horizontal='center', vertical='top')
ws['B22'].border = thin_border

submit_info = """① 참가신청서 1부 ② 서약서 1부 ③ 개인정보 제공 및 수집·이용 동의서 1인 1부
④ 공모전 작품 1종

- Challenge: 상세 PPT 파일 별도 첨부 (20페이지 이상)
- Create: 영상 파일 별도 첨부 (5분 내외 ±1분)
- Communicative: 위 '작품내용'란에 상세 작성 (500자×질문수)"""

ws['C22'] = submit_info
ws['C22'].font = Font(name="맑은 고딕", size=9)
ws['C22'].alignment = top_left_align
ws['C22'].border = thin_border
ws.merge_cells('C22:H22')
ws.row_dimensions[22].height = 70

ws.row_dimensions[23].height = 5

# 하단 안내문
ws['B24'] = '위 학생 및 기업에서는 울산대학교에서 시행하는 현장실습 공모전에 참가 신청 및 추진합니다.'
ws['B24'].font = normal_font
ws['B24'].alignment = center_align
ws.merge_cells('B24:H24')
ws.row_dimensions[24].height = 20

# 날짜
ws['B26'] = '2025.     .     .'
ws['B26'].font = normal_font
ws['B26'].alignment = center_align
ws.merge_cells('B26:H26')

# 서명
ws['E28'] = '신청자:'
ws['E28'].font = normal_font
ws['E28'].alignment = Alignment(horizontal='right', vertical='center')

ws['F28'] = '                    (인)'
ws['F28'].font = normal_font
ws['F28'].alignment = left_align
ws.merge_cells('F28:H28')

# 데이터 유효성 검사를 위한 목록 시트 생성
ws_list = wb.create_sheet("목록")
ws_list['A1'] = 'Challenge'
ws_list['A2'] = 'Create'
ws_list['A3'] = 'Communicative'

# 데이터 유효성 검사 추가 (드롭다운)
dv = DataValidation(type="list", formula1="목록!$A$1:$A$3", allow_blank=False)
dv.error = '목록에서 선택해주세요'
dv.errorTitle = '잘못된 입력'
dv.prompt = 'Challenge, Create, Communicative 중 선택'
dv.promptTitle = '참가구분 선택'
ws.add_data_validation(dv)
dv.add(ws['C3'])

# 목록 시트 숨기기
ws_list.sheet_state = 'hidden'

# 파일 저장
wb.save('신청서_공모전_팀신청_v3.xlsx')
print("팀 신청 가능한 템플릿이 생성되었습니다: 신청서_공모전_팀신청_v3.xlsx")
print("\n[데이터 추출용 고정 셀 위치]")
print("참가구분: C3")
print("기업명: C4")
print("담당자 성명: D6, 부서: F6, 직위: H6")
print("담당자 휴대전화: D7, E-mail: G7")
print("\n[신청자 정보 - 세로 반복 구조]")
print("대표신청자: D9(성명), F9(학부과), H9(학번), D10(학년), F10(휴대전화), H10(E-mail)")
print("팀원1: D11(성명), F11(학부과), H11(학번), D12(학년), F12(휴대전화), H12(E-mail)")
print("팀원2: D13(성명), F13(학부과), H13(학번), D14(학년), F14(휴대전화), H14(E-mail)")
print("팀원3: D15(성명), F15(학부과), H15(학번), D16(학년), F16(휴대전화), H16(E-mail)")
print("\n제목: C18")
print("주제: C19")
print("작품내용: C20")
