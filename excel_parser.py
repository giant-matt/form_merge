"""
Excel 신청서 파싱 모듈
신청서 양식에서 데이터를 추출합니다.
"""

import openpyxl
from openpyxl.utils import get_column_letter
import logging
import config

logger = logging.getLogger(__name__)


class ApplicationFormParser:
    """신청서 Excel 파일 파싱 클래스"""

    def __init__(self, excel_path):
        """
        Args:
            excel_path: Excel 파일 경로
        """
        self.excel_path = excel_path
        self.workbook = None
        self.sheet = None

    def load_workbook(self):
        """워크북 로드"""
        try:
            self.workbook = openpyxl.load_workbook(self.excel_path, data_only=True)
            self.sheet = self.workbook['신청서']
            logger.info(f"Excel 파일 로드 성공: {self.excel_path}")
            return True
        except Exception as e:
            logger.error(f"Excel 파일 로드 실패: {e}")
            return False

    def get_cell_value(self, cell_address):
        """셀 값 가져오기 (공백 제거)"""
        try:
            value = self.sheet[cell_address].value
            if value is not None:
                return str(value).strip()
            return ""
        except Exception as e:
            logger.warning(f"셀 값 가져오기 실패 ({cell_address}): {e}")
            return ""

    def parse_basic_info(self):
        """기본 정보 파싱"""
        try:
            basic_info = {
                '대상_시기': self.get_cell_value(config.EXCEL_CELL_MAP['대상_시기']),
                '실습_유형': self.get_cell_value(config.EXCEL_CELL_MAP['실습_유형']),
                '참여_부문': self.get_cell_value(config.EXCEL_CELL_MAP['참여_부문']),
                '제목': self.get_cell_value(config.EXCEL_CELL_MAP['제목']),
                '주제': self.get_cell_value(config.EXCEL_CELL_MAP['주제']),
                '기업명': self.get_cell_value(config.EXCEL_CELL_MAP['기업명'])
            }

            logger.info("기본 정보 파싱 완료")
            return basic_info

        except Exception as e:
            logger.error(f"기본 정보 파싱 실패: {e}")
            return None

    def parse_supervisor_info(self):
        """현장교육담당자 정보 파싱"""
        try:
            supervisor_info = {
                '성명': self.get_cell_value(config.EXCEL_CELL_MAP['담당자_성명']),
                '부서': self.get_cell_value(config.EXCEL_CELL_MAP['담당자_부서']),
                '직위': self.get_cell_value(config.EXCEL_CELL_MAP['담당자_직위']),
                '휴대전화': self.get_cell_value(config.EXCEL_CELL_MAP['담당자_휴대전화']),
                '이메일': self.get_cell_value(config.EXCEL_CELL_MAP['담당자_이메일'])
            }

            logger.info("현장교육담당자 정보 파싱 완료")
            return supervisor_info

        except Exception as e:
            logger.error(f"현장교육담당자 정보 파싱 실패: {e}")
            return None

    def parse_students_info(self):
        """학생 정보 파싱 (테이블 형식)"""
        try:
            students = []
            start_row = config.EXCEL_CELL_MAP['학생_시작_행']
            max_row = config.EXCEL_CELL_MAP['학생_최대_행']

            for row_num in range(start_row, max_row + 1):
                # 각 열의 값 가져오기
                student_data = {}
                has_data = False

                for field_name, col_letter in config.STUDENT_COLUMNS.items():
                    cell_address = f"{col_letter}{row_num}"
                    value = self.get_cell_value(cell_address)
                    student_data[field_name] = value

                    # 성명이 있으면 유효한 데이터로 간주
                    if field_name == '성명' and value:
                        has_data = True

                # 유효한 데이터가 있으면 추가
                if has_data:
                    # 헤더 행 건너뛰기 (성명 값이 "성명"이면 헤더)
                    if student_data.get('성명') in ['성명', '구분']:
                        logger.debug(f"헤더 행 건너뛰기: {row_num}")
                        continue

                    # 대표 학생 여부 확인 (첫 번째 유효 데이터가 대표)
                    if len(students) == 0:
                        student_data['대표여부'] = True
                    else:
                        student_data['대표여부'] = False

                    students.append(student_data)
                    logger.debug(f"학생 {len(students)}: {student_data['성명']}")

            logger.info(f"학생 정보 파싱 완료: {len(students)}명")
            return students

        except Exception as e:
            logger.error(f"학생 정보 파싱 실패: {e}")
            return []

    def parse_all(self):
        """전체 데이터 파싱"""
        try:
            # 워크북 로드
            if not self.load_workbook():
                return None

            # 모든 정보 파싱
            data = {
                '기본정보': self.parse_basic_info(),
                '담당자정보': self.parse_supervisor_info(),
                '학생정보': self.parse_students_info()
            }

            # 유효성 검사
            if not data['기본정보'] or not data['학생정보']:
                logger.error("필수 데이터가 누락되었습니다")
                return None

            # 대표 학생 정보 추출
            representative = next((s for s in data['학생정보'] if s.get('대표여부')), None)
            if representative:
                data['대표학생'] = representative
            else:
                logger.warning("대표 학생 정보를 찾을 수 없습니다")

            # 워크북 닫기
            self.workbook.close()

            logger.info("전체 데이터 파싱 완료")
            return data

        except Exception as e:
            logger.error(f"데이터 파싱 실패: {e}")
            if self.workbook:
                self.workbook.close()
            return None

    def get_folder_name(self, data):
        """
        폴더명 생성
        형식: {참가부문}_{실습유형}_{학번}_{이름}
        예: Challenge_장기현장실습_20210001_홍길동
        """
        try:
            basic_info = data['기본정보']
            representative = data.get('대표학생')

            if not representative:
                logger.error("대표 학생 정보가 없습니다")
                return None

            # 참가 부문 약어 변환
            category = basic_info['참여_부문']
            category_short = config.CATEGORY_SHORT.get(category, category)

            # 폴더명 생성
            folder_name = f"{category_short}_{basic_info['실습_유형']}_{representative['학번']}_{representative['성명']}"

            # 파일명으로 사용할 수 없는 문자 제거
            invalid_chars = ['<', '>', ':', '"', '/', '\\', '|', '?', '*']
            for char in invalid_chars:
                folder_name = folder_name.replace(char, '_')

            logger.info(f"폴더명 생성: {folder_name}")
            return folder_name

        except Exception as e:
            logger.error(f"폴더명 생성 실패: {e}")
            return None


def find_excel_file(directory):
    """
    디렉토리에서 신청서 Excel 파일 찾기

    Args:
        directory: 검색할 디렉토리 경로

    Returns:
        str: Excel 파일 경로 또는 None
    """
    import os

    try:
        for filename in os.listdir(directory):
            if filename.endswith(('.xlsx', '.xls')) and not filename.startswith('~$'):
                file_path = os.path.join(directory, filename)
                logger.info(f"Excel 파일 발견: {filename}")
                return file_path

        logger.warning(f"Excel 파일을 찾을 수 없습니다: {directory}")
        return None

    except Exception as e:
        logger.error(f"Excel 파일 검색 실패: {e}")
        return None


if __name__ == "__main__":
    # 테스트 코드
    import sys
    import os

    print("========== Excel 파싱 테스트 ==========")

    # 템플릿 파일로 테스트
    test_file = config.TEMPLATE_PATH

    if not os.path.exists(test_file):
        print(f"✗ 테스트 파일이 없습니다: {test_file}")
        sys.exit(1)

    print(f"테스트 파일: {test_file}")

    # 파서 생성 및 파싱
    parser = ApplicationFormParser(test_file)
    data = parser.parse_all()

    if data:
        print("\n✓ 파싱 성공!")
        print("\n[기본 정보]")
        for key, value in data['기본정보'].items():
            print(f"  {key}: {value}")

        print("\n[담당자 정보]")
        for key, value in data['담당자정보'].items():
            print(f"  {key}: {value}")

        print(f"\n[학생 정보] ({len(data['학생정보'])}명)")
        for i, student in enumerate(data['학생정보'], 1):
            print(f"  학생{i}: {student['성명']} ({student['학번']}) - 대표: {student['대표여부']}")

        # 폴더명 생성 테스트
        folder_name = parser.get_folder_name(data)
        if folder_name:
            print(f"\n[생성될 폴더명]")
            print(f"  {folder_name}")

    else:
        print("\n✗ 파싱 실패")

    print("\n" + "=" * 50)
