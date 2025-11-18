"""
테스트용 Excel 파일만 생성 (이메일 발송 없음)
"""

import os
import sys
from openpyxl import load_workbook

# send_test_emails.py에서 데이터 가져오기
sys.path.append(os.path.dirname(__file__))
from send_test_emails import TEST_DATA, TEMPLATE_PATH, TEMP_DIR

def create_excel_application(template_path, save_path, data):
    """Excel 신청서 생성"""
    try:
        # 템플릿 로드
        wb = load_workbook(template_path)
        ws = wb['신청서']

        # 기본 정보 입력
        ws['C4'] = data['실습유형']
        ws['C5'] = data['참여부문']
        ws['C7'] = data['제목']
        ws['C8'] = data['주제']
        ws['C9'] = data['기업명']

        # 담당자 정보
        담당자 = data['담당자']
        ws['C12'] = 담당자['성명']
        ws['D12'] = 담당자['부서']
        ws['E12'] = 담당자['직위']
        ws['F12'] = 담당자['휴대전화']
        ws['H12'] = 담당자['이메일']

        # 대표 학생 정보
        대표 = data['대표학생']
        ws['B15'] = '대표'  # 구분
        ws['C15'] = 대표['성명']
        ws['D15'] = 대표['학부과']
        ws['E15'] = 대표['학번']
        ws['F15'] = 대표['학년']
        ws['G15'] = 대표['휴대전화']
        ws['H15'] = 대표['이메일']

        # 팀원 정보 (있는 경우)
        row = 16
        for i in range(1, 10):
            key = f'팀원{i}'
            if key in data:
                팀원 = data[key]
                ws[f'B{row}'] = '팀원'  # 구분
                ws[f'C{row}'] = 팀원['성명']
                ws[f'D{row}'] = 팀원['학부과']
                ws[f'E{row}'] = 팀원['학번']
                ws[f'F{row}'] = 팀원['학년']
                ws[f'G{row}'] = 팀원['휴대전화']
                ws[f'H{row}'] = 팀원['이메일']
                row += 1

        # 저장
        wb.save(save_path)
        print(f"  [OK] Excel 생성: {os.path.basename(save_path)}")
        return True

    except Exception as e:
        print(f"  [FAIL] Excel 생성 실패: {e}")
        return False


if __name__ == "__main__":
    print("=" * 70)
    print("테스트 Excel 파일 8개 생성 (이메일 발송 없음)")
    print("=" * 70)
    print()

    # 임시 디렉토리 생성
    os.makedirs(TEMP_DIR, exist_ok=True)
    print(f"[INFO] 저장 경로: {TEMP_DIR}")
    print()

    # 템플릿 확인
    if not os.path.exists(TEMPLATE_PATH):
        print(f"[ERROR] 템플릿 파일을 찾을 수 없습니다: {TEMPLATE_PATH}")
        exit(1)

    print(f"[OK] 템플릿 파일 확인: {os.path.basename(TEMPLATE_PATH)}")
    print()

    # 통계
    success_count = 0

    # 각 테스트 데이터 처리
    for idx, test in enumerate(TEST_DATA, 1):
        print(f"[{idx}/8] 생성 중: {test['이름']} ({test['참가부문']})")

        # Excel 신청서 생성
        save_path = os.path.join(TEMP_DIR, test['filename'])
        if create_excel_application(TEMPLATE_PATH, save_path, test['data']):
            success_count += 1
        print()

    # 결과 출력
    print("=" * 70)
    print("생성 결과")
    print("=" * 70)
    print(f"[OK] 성공: {success_count}/8개")
    print(f"[INFO] 저장 위치: {TEMP_DIR}")
    print()
    print("첫 번째 파일을 열어서 확인해보세요!")
    print("=" * 70)
