from openpyxl import load_workbook
import sys

# UTF-8 인코딩 설정
if sys.stdout.encoding != 'utf-8':
    import io
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')

# 워크북 로드
wb = load_workbook('신청서_공모전_테이블형_v4.xlsx')
ws = wb.active

print("=" * 80)
print("데이터 추출 대상 셀 분석")
print("=" * 80)

# 흰색 배경(입력 셀) 찾기 함수
def is_input_cell(cell):
    fill = cell.fill
    if not fill or not fill.start_color:
        return True  # 배경색 없으면 흰색

    color_code = str(fill.start_color.rgb) if hasattr(fill.start_color, 'rgb') else '00000000'

    # 회색이나 파랑색이 아니면 입력 셀
    if 'D9D9D9' in color_code or '4472C4' in color_code:
        return False
    return True

# 데이터 추출 대상 정리
print("\n[1. 공통 정보]")

# 참가구분
if ws['C3'].value and is_input_cell(ws['C3']):
    print(f"참가구분: C3 = {ws['C3'].value}")

# 기업명
if ws['C4'].value and is_input_cell(ws['C4']):
    print(f"기업명: C4 = {ws['C4'].value}")

# 담당자 정보 찾기
print("\n[2. 현장교육담당자]")
담당자_행 = None
for row in range(5, 10):
    if ws[f'B{row}'].value and '담당자' in str(ws[f'B{row}'].value):
        담당자_행 = row
        break

if 담당자_행:
    # 담당자 헤더 행 찾기
    헤더_행 = 담당자_행
    if '성명' in str(ws[f'C{헤더_행}'].value):
        데이터_행 = 헤더_행 + 1
    else:
        데이터_행 = 헤더_행
        헤더_행 = None

    print(f"담당자 데이터 행: {데이터_행}")
    for col in ['C', 'D', 'E', 'F', 'G', 'H']:
        cell_ref = f'{col}{데이터_행}'
        if is_input_cell(ws[cell_ref]):
            print(f"  {cell_ref}: {ws[cell_ref].value}")

# 신청자 테이블 찾기
print("\n[3. 신청자 정보 (테이블)]")
테이블_시작_행 = None

for row in range(8, 15):
    if ws[f'B{row}'].value and '구분' in str(ws[f'B{row}'].value):
        테이블_시작_행 = row
        break

if 테이블_시작_행:
    print(f"테이블 헤더 행: {테이블_시작_행}")
    print(f"헤더: ", end="")
    for col in ['B', 'C', 'D', 'E', 'F', 'G', 'H']:
        print(f"{ws[f'{col}{테이블_시작_행}'].value} | ", end="")
    print()

    # 데이터 행들 (헤더 다음 4행)
    print(f"\n신청자 데이터 행: {테이블_시작_행+1} ~ {테이블_시작_행+4}")
    for data_row in range(테이블_시작_행+1, 테이블_시작_행+5):
        print(f"\n행{data_row}: {ws[f'B{data_row}'].value}")
        for col in ['C', 'D', 'E', 'F', 'G', 'H']:
            cell_ref = f'{col}{data_row}'
            if is_input_cell(ws[cell_ref]):
                val = ws[cell_ref].value if ws[cell_ref].value else "(빈칸)"
                print(f"  {cell_ref}: {val}")

# 제목/주제/작품내용 찾기
print("\n[4. 작품 정보]")
for row in range(테이블_시작_행+5 if 테이블_시작_행 else 14, 25):
    label = ws[f'B{row}'].value
    if label:
        if '제목' in str(label):
            if is_input_cell(ws[f'C{row}']):
                print(f"제목: C{row} = {ws[f'C{row}'].value}")
        elif '주제' in str(label):
            if is_input_cell(ws[f'C{row}']):
                print(f"주제: C{row} = {ws[f'C{row}'].value}")
        elif '작품' in str(label) or '내용' in str(label):
            if is_input_cell(ws[f'C{row}']):
                content = ws[f'C{row}'].value
                preview = str(content)[:50] if content else "(빈칸)"
                print(f"작품내용: C{row} = {preview}...")

print("\n" + "=" * 80)
print("데이터 추출 셀 위치 요약")
print("=" * 80)

# 최종 정리
결과 = {
    '참가구분': 'C3',
    '기업명': 'C4',
}

if 담당자_행:
    결과['담당자_행'] = 데이터_행

if 테이블_시작_행:
    결과['신청자_헤더행'] = 테이블_시작_행
    결과['신청자_데이터행'] = f"{테이블_시작_행+1}~{테이블_시작_행+4}"

for key, value in 결과.items():
    print(f"{key}: {value}")
