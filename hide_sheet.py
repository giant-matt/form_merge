from openpyxl import load_workbook

# 워크북 로드
wb = load_workbook('신청서_공모전_v2.xlsx')

print(f"현재 시트 목록: {wb.sheetnames}")

# '목록' 시트 찾기
if '목록' in wb.sheetnames:
    # 목록 시트 숨기기
    wb['목록'].sheet_state = 'hidden'
    print("'목록' 시트를 숨겼습니다.")
else:
    print("'목록' 시트를 찾을 수 없습니다.")

# 저장
wb.save('신청서_공모전_v2.xlsx')
print("파일이 저장되었습니다.")
