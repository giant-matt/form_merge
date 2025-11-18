"""
데이터 취합 모듈
신청서 데이터를 하나의 Excel 파일로 취합합니다.
"""

import os
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from datetime import datetime
import logging
import config

logger = logging.getLogger(__name__)


class DataAggregator:
    """데이터 취합 클래스"""

    def __init__(self):
        """초기화"""
        self.excel_path = os.path.join(config.BASE_SAVE_PATH, config.AGGREGATED_EXCEL_NAME)
        self.workbook = None
        self.sheet = None

    def create_new_workbook(self):
        """새로운 취합 Excel 생성"""
        try:
            self.workbook = openpyxl.Workbook()
            self.sheet = self.workbook.active
            self.sheet.title = "신청서 취합"

            # 헤더 스타일
            header_font = Font(name="맑은 고딕", size=11, bold=True, color="FFFFFF")
            header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
            header_align = Alignment(horizontal='center', vertical='center')
            thin_border = Border(
                left=Side(style='thin'),
                right=Side(style='thin'),
                top=Side(style='thin'),
                bottom=Side(style='thin')
            )

            # 헤더 생성
            headers = [
                '번호', '접수일시', '실습유형', '참여부문', '제목', '주제', '기업명',
                '담당자_성명', '담당자_부서', '담당자_직위', '담당자_휴대전화', '담당자_이메일',
                '대표학생_성명', '대표학생_학부과', '대표학생_학번', '대표학생_학년',
                '대표학생_휴대전화', '대표학생_이메일',
                '팀원수', '팀원정보',
                '신청서', '서약서', '개인정보동의서', '공모전출품작개요서', '공모전작품',
                '폴더명', '비고'
            ]

            for col_num, header in enumerate(headers, 1):
                cell = self.sheet.cell(row=1, column=col_num)
                cell.value = header
                cell.font = header_font
                cell.fill = header_fill
                cell.alignment = header_align
                cell.border = thin_border

            # 열 너비 설정
            column_widths = {
                'A': 6, 'B': 16, 'C': 12, 'D': 16, 'E': 30, 'F': 30, 'G': 20,
                'H': 10, 'I': 12, 'J': 10, 'K': 14, 'L': 25,
                'M': 10, 'N': 20, 'O': 12, 'P': 8, 'Q': 14, 'R': 25,
                'S': 8, 'T': 50,
                'U': 8, 'V': 8, 'W': 12, 'X': 14, 'Y': 10,  # 필수 파일 체크 컬럼
                'Z': 50, 'AA': 20
            }

            for col, width in column_widths.items():
                self.sheet.column_dimensions[col].width = width

            # 행 높이
            self.sheet.row_dimensions[1].height = 25

            # 파일 저장
            self.workbook.save(self.excel_path)
            logger.info(f"새로운 취합 Excel 생성: {self.excel_path}")

        except Exception as e:
            logger.error(f"취합 Excel 생성 실패: {e}")
            raise

    def load_or_create_workbook(self):
        """기존 파일 로드 또는 새로 생성"""
        try:
            if os.path.exists(self.excel_path):
                # 기존 파일 로드
                self.workbook = openpyxl.load_workbook(self.excel_path)
                self.sheet = self.workbook.active
                logger.info(f"기존 취합 Excel 로드: {self.excel_path}")
            else:
                # 새로 생성
                self.create_new_workbook()

        except Exception as e:
            logger.error(f"워크북 로드/생성 실패: {e}")
            raise

    def add_application_data(self, data, email_info, folder_name, file_check_results=None, has_naver_link=False):
        """
        신청서 데이터 추가

        Args:
            data: 파싱된 신청서 데이터
            email_info: 이메일 정보
            folder_name: 생성된 폴더명
            file_check_results: 필수 파일 체크 결과 (dict)
            has_naver_link: 네이버 마이박스 링크 감지 여부 (bool)
        """
        try:
            # 워크북 로드
            if not self.workbook:
                self.load_or_create_workbook()

            # 다음 행 번호
            next_row = self.sheet.max_row + 1

            # 기본 정보
            basic_info = data['기본정보']
            supervisor_info = data['담당자정보']
            representative = data.get('대표학생', {})
            students = data['학생정보']

            # 팀원 정보 문자열 생성
            team_members_info = []
            for student in students:
                if not student.get('대표여부'):
                    member_str = f"{student['성명']}({student['학번']})"
                    team_members_info.append(member_str)

            team_members_text = ", ".join(team_members_info) if team_members_info else "-"

            # 데이터 행 추가
            # 날짜/시간에서 timezone 제거
            received_time = email_info.get('received_time', datetime.now())
            if hasattr(received_time, 'replace'):
                received_time = received_time.replace(tzinfo=None)

            # 필수 파일 체크 결과
            if file_check_results is None:
                file_check_results = {
                    '신청서': 'N',
                    '서약서': 'N',
                    '개인정보동의서': 'N',
                    '공모전출품작개요서': 'N',
                    '공모전작품': 'N'
                }

            # 비고란 생성
            remarks_list = []

            # 증빙자료 오류 체크
            has_missing_files = any(value == 'N' for value in file_check_results.values())
            if has_missing_files:
                remarks_list.append('증빙자료 오류')

            # 네이버 마이박스 링크 감지
            if has_naver_link:
                remarks_list.append('네이버 대용량')

            remarks = ', '.join(remarks_list) if remarks_list else ''

            row_data = [
                next_row - 1,  # 번호
                received_time,  # 접수일시 (timezone 제거)
                basic_info.get('실습_유형', ''),
                basic_info.get('참여_부문', ''),
                basic_info.get('제목', ''),
                basic_info.get('주제', ''),
                basic_info.get('기업명', ''),
                supervisor_info.get('성명', ''),
                supervisor_info.get('부서', ''),
                supervisor_info.get('직위', ''),
                supervisor_info.get('휴대전화', ''),
                supervisor_info.get('이메일', ''),
                representative.get('성명', ''),
                representative.get('학부과', ''),
                representative.get('학번', ''),
                representative.get('학년', ''),
                representative.get('휴대전화', ''),
                representative.get('이메일', ''),
                len(students) - 1,  # 팀원수 (대표 제외)
                team_members_text,
                file_check_results.get('신청서', 'N'),
                file_check_results.get('서약서', 'N'),
                file_check_results.get('개인정보동의서', 'N'),
                file_check_results.get('공모전출품작개요서', 'N'),
                file_check_results.get('공모전작품', 'N'),
                folder_name,
                remarks  # 비고
            ]

            # 셀 스타일
            normal_font = Font(name="맑은 고딕", size=10)
            center_align = Alignment(horizontal='center', vertical='center')
            left_align = Alignment(horizontal='left', vertical='center', wrap_text=True)
            thin_border = Border(
                left=Side(style='thin'),
                right=Side(style='thin'),
                top=Side(style='thin'),
                bottom=Side(style='thin')
            )

            # 데이터 입력
            hyperlink_font = Font(name="맑은 고딕", size=10, color="0563C1", underline="single")

            for col_num, value in enumerate(row_data, 1):
                cell = self.sheet.cell(row=next_row, column=col_num)
                cell.value = value
                cell.font = normal_font
                cell.border = thin_border

                # 정렬
                if col_num in [1, 2, 3, 4, 16, 19]:  # 번호, 일시, 유형, 부문, 학년, 팀원수
                    cell.alignment = center_align
                else:
                    cell.alignment = left_align

                # 폴더명에 하이퍼링크 추가 (26번째 열)
                if col_num == 26:
                    folder_path = os.path.join(config.BASE_SAVE_PATH, value)
                    cell.hyperlink = folder_path
                    cell.font = hyperlink_font

            # 행 높이
            self.sheet.row_dimensions[next_row].height = 30

            # 파일 저장
            self.workbook.save(self.excel_path)
            logger.info(f"데이터 추가 완료: {representative.get('성명', 'Unknown')} (행 {next_row})")

        except Exception as e:
            logger.error(f"데이터 추가 실패: {e}")
            raise

    def get_submission_count(self):
        """총 제출 건수 조회"""
        try:
            if not self.workbook:
                self.load_or_create_workbook()

            # 헤더 제외한 행 수
            count = self.sheet.max_row - 1
            return max(0, count)

        except Exception as e:
            logger.error(f"제출 건수 조회 실패: {e}")
            return 0

    def close(self):
        """워크북 닫기"""
        try:
            if self.workbook:
                self.workbook.close()
                logger.debug("워크북 닫기 완료")
        except Exception as e:
            logger.warning(f"워크북 닫기 실패: {e}")


if __name__ == "__main__":
    # 테스트 코드
    print("========== 데이터 취합 모듈 테스트 ==========")

    try:
        aggregator = DataAggregator()
        print("✓ DataAggregator 생성")

        # 워크북 로드/생성
        aggregator.load_or_create_workbook()
        print(f"✓ 워크북 로드/생성: {aggregator.excel_path}")

        # 제출 건수 확인
        count = aggregator.get_submission_count()
        print(f"✓ 현재 제출 건수: {count}건")

        # 테스트 데이터 추가
        test_data = {
            '기본정보': {
                '대상_시기': '2025년 하반기',
                '실습_유형': '장기현장실습',
                '참여_부문': 'Challenge',
                '제목': '테스트 제목',
                '주제': '테스트 주제',
                '기업명': '테스트 기업'
            },
            '담당자정보': {
                '성명': '김담당',
                '부서': '개발팀',
                '직위': '팀장',
                '휴대전화': '010-1234-5678',
                '이메일': 'test@company.com'
            },
            '대표학생': {
                '성명': '홍길동',
                '학부과': '컴퓨터공학부',
                '학번': '20210001',
                '학년': '3',
                '휴대전화': '010-9876-5432',
                '이메일': 'student@ulsan.ac.kr',
                '대표여부': True
            },
            '학생정보': [
                {
                    '성명': '홍길동',
                    '학부과': '컴퓨터공학부',
                    '학번': '20210001',
                    '학년': '3',
                    '휴대전화': '010-9876-5432',
                    '이메일': 'student@ulsan.ac.kr',
                    '대표여부': True
                }
            ]
        }

        test_email_info = {
            'received_time': datetime.now(),
            'subject': '[2025-하반기 현장실습 공모전 신청]_Challenge_20210001_홍길동',
            'sender': 'test@ulsan.ac.kr'
        }

        test_folder_name = 'Challenge_장기현장실습_20210001_홍길동'

        print("\n테스트 데이터 추가 중...")
        aggregator.add_application_data(test_data, test_email_info, test_folder_name)
        print("✓ 테스트 데이터 추가 완료")

        # 업데이트된 제출 건수
        new_count = aggregator.get_submission_count()
        print(f"✓ 업데이트된 제출 건수: {new_count}건")

        aggregator.close()

    except Exception as e:
        print(f"✗ 오류 발생: {e}")

    print("\n" + "=" * 50)
