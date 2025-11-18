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
ws.column_dimensions['C'].width = 12
ws.column_dimensions['D'].width = 15
ws.column_dimensions['E'].width = 12
ws.column_dimensions['F'].width = 10
ws.column_dimensions['G'].width = 15
ws.column_dimensions['H'].width = 20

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

ws['C3'] = 'Challenge / Create / Communicative 중 선택'
ws['C3'].font = normal_font
ws['C3'].fill = input_fill
ws['C3'].alignment = left_align
ws['C3'].border = thin_border
ws.merge_cells('C3:H3')
ws.row_dimensions[3].height = 25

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

# 담당자 - 행1
ws['C6'] = '성명'
ws['C6'].font = label_font
ws['C6'].fill = label_fill
ws['C6'].alignment = center_align
ws['C6'].border = thin_border

ws['D6'] = '부서'
ws['D6'].font = label_font
ws['D6'].fill = label_fill
ws['D6'].alignment = center_align
ws['D6'].border = thin_border

ws['E6'] = '직위'
ws['E6'].font = label_font
ws['E6'].fill = label_fill
ws['E6'].alignment = center_align
ws['E6'].border = thin_border

ws['F6'] = '휴대전화'
ws['F6'].font = label_font
ws['F6'].fill = label_fill
ws['F6'].alignment = center_align
ws['F6'].border = thin_border
ws.merge_cells('F6:G6')

ws['H6'] = 'E-mail'
ws['H6'].font = label_font
ws['H6'].fill = label_fill
ws['H6'].alignment = center_align
ws['H6'].border = thin_border

# 담당자 - 행2 (입력칸)
ws['C7'].fill = input_fill
ws['C7'].border = thin_border

ws['D7'].fill = input_fill
ws['D7'].border = thin_border

ws['E7'].fill = input_fill
ws['E7'].border = thin_border

ws['F7'].fill = input_fill
ws['F7'].border = thin_border
ws.merge_cells('F7:G7')

ws['H7'].fill = input_fill
ws['H7'].border = thin_border

ws.row_dimensions[8].height = 5

# 신청자 테이블 헤더
ws['B9'] = '구분'
ws['B9'].font = label_font
ws['B9'].fill = label_fill
ws['B9'].alignment = center_align
ws['B9'].border = thin_border

ws['C9'] = '성명'
ws['C9'].font = label_font
ws['C9'].fill = label_fill
ws['C9'].alignment = center_align
ws['C9'].border = thin_border

ws['D9'] = '학부(과)'
ws['D9'].font = label_font
ws['D9'].fill = label_fill
ws['D9'].alignment = center_align
ws['D9'].border = thin_border

ws['E9'] = '학번'
ws['E9'].font = label_font
ws['E9'].fill = label_fill
ws['E9'].alignment = center_align
ws['E9'].border = thin_border

ws['F9'] = '학년'
ws['F9'].font = label_font
ws['F9'].fill = label_fill
ws['F9'].alignment = center_align
ws['F9'].border = thin_border

ws['G9'] = '휴대전화'
ws['G9'].font = label_font
ws['G9'].fill = label_fill
ws['G9'].alignment = center_align
ws['G9'].border = thin_border

ws['H9'] = 'E-mail'
ws['H9'].font = label_font
ws['H9'].fill = label_fill
ws['H9'].alignment = center_align
ws['H9'].border = thin_border

ws.row_dimensions[9].height = 20

# 신청자 데이터 행 생성 함수
def create_member_row(row_num, member_label):
    ws[f'B{row_num}'] = member_label
    ws[f'B{row_num}'].font = label_font
    ws[f'B{row_num}'].fill = label_fill
    ws[f'B{row_num}'].alignment = center_align
    ws[f'B{row_num}'].border = thin_border

    for col in ['C', 'D', 'E', 'F', 'G', 'H']:
        ws[f'{col}{row_num}'].fill = input_fill
        ws[f'{col}{row_num}'].border = thin_border

    ws.row_dimensions[row_num].height = 20

# 대표신청자 (필수)
create_member_row(10, '대표신청자')

# 팀원1 (선택)
create_member_row(11, '팀원1 (선택)')

# 팀원2 (선택)
create_member_row(12, '팀원2 (선택)')

# 팀원3 (선택)
create_member_row(13, '팀원3 (선택)')

ws.row_dimensions[14].height = 5

# 제목
ws['B15'] = '제목'
ws['B15'].font = label_font
ws['B15'].fill = label_fill
ws['B15'].alignment = center_align
ws['B15'].border = thin_border

ws['C15'].fill = input_fill
ws['C15'].border = thin_border
ws.merge_cells('C15:H15')
ws.row_dimensions[15].height = 20

# 주제
ws['B16'] = '주제'
ws['B16'].font = label_font
ws['B16'].fill = label_fill
ws['B16'].alignment = center_align
ws['B16'].border = thin_border

ws['C16'].fill = input_fill
ws['C16'].border = thin_border
ws.merge_cells('C16:H16')
ws.row_dimensions[16].height = 20

# 작품내용
ws['B17'] = '작품내용'
ws['B17'].font = label_font
ws['B17'].fill = label_fill
ws['B17'].alignment = Alignment(horizontal='center', vertical='top')
ws['B17'].border = thin_border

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

ws['C17'] = content_guide
ws['C17'].font = guide_font
ws['C17'].fill = input_fill
ws['C17'].alignment = top_left_align
ws['C17'].border = thin_border
ws.merge_cells('C17:H17')
ws.row_dimensions[17].height = 200

ws.row_dimensions[18].height = 5

# 제출자료 안내
ws['B19'] = '제출자료'
ws['B19'].font = label_font
ws['B19'].fill = label_fill
ws['B19'].alignment = Alignment(horizontal='center', vertical='top')
ws['B19'].border = thin_border

submit_info = """① 참가신청서 1부 ② 서약서 1부 ③ 개인정보 제공 및 수집·이용 동의서 1인 1부
④ 공모전 작품 1종

- Challenge: 상세 PPT 파일 별도 첨부 (20페이지 이상)
- Create: 영상 파일 별도 첨부 (5분 내외 ±1분)
- Communicative: 위 '작품내용'란에 상세 작성 (500자×질문수)"""

ws['C19'] = submit_info
ws['C19'].font = Font(name="맑은 고딕", size=9)
ws['C19'].alignment = top_left_align
ws['C19'].border = thin_border
ws.merge_cells('C19:H19')
ws.row_dimensions[19].height = 70

ws.row_dimensions[20].height = 5

# 하단 안내문
ws['B21'] = '위 학생 및 기업에서는 울산대학교에서 시행하는 현장실습 공모전에 참가 신청 및 추진합니다.'
ws['B21'].font = normal_font
ws['B21'].alignment = center_align
ws.merge_cells('B21:H21')
ws.row_dimensions[21].height = 20

# 날짜
ws['B23'] = '2025.     .     .'
ws['B23'].font = normal_font
ws['B23'].alignment = center_align
ws.merge_cells('B23:H23')

# 서명
ws['E25'] = '신청자:'
ws['E25'].font = normal_font
ws['E25'].alignment = Alignment(horizontal='right', vertical='center')

ws['F25'] = '                    (인)'
ws['F25'].font = normal_font
ws['F25'].alignment = left_align
ws.merge_cells('F25:H25')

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
wb.save('신청서_공모전_테이블형_v4.xlsx')
print("테이블 형식 템플릿이 생성되었습니다: 신청서_공모전_테이블형_v4.xlsx")
print("\n[데이터 추출용 고정 셀 위치]")
print("참가구분: C3")
print("기업명: C4")
print("담당자: C7(성명), D7(부서), E7(직위), F7(휴대전화), H7(E-mail)")
print("\n[신청자 정보 - 테이블 형식 (1행=1명)]")
print("헤더 행9: 구분 | 성명 | 학부(과) | 학번 | 학년 | 휴대전화 | E-mail")
print("대표신청자 행10: B10(구분) | C10(성명) | D10(학부과) | E10(학번) | F10(학년) | G10(휴대전화) | H10(E-mail)")
print("팀원1 행11: B11(구분) | C11(성명) | D11(학부과) | E11(학번) | F11(학년) | G11(휴대전화) | H11(E-mail)")
print("팀원2 행12: B12(구분) | C12(성명) | D12(학부과) | E12(학번) | F12(학년) | G12(휴대전화) | H12(E-mail)")
print("팀원3 행13: B13(구분) | C13(성명) | D13(학부과) | E13(학번) | F13(학년) | G13(휴대전화) | H13(E-mail)")
print("\n제목: C15")
print("주제: C16")
print("작품내용: C17")
