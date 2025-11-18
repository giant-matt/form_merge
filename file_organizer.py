"""
파일 정리 모듈
첨부파일을 적절한 폴더로 정리하고 ZIP 파일 압축 해제를 처리합니다.
"""

import os
import shutil
import zipfile
import logging
import config

logger = logging.getLogger(__name__)


class FileOrganizer:
    """파일 정리 클래스"""

    def __init__(self, base_path):
        """
        Args:
            base_path: 기본 저장 경로
        """
        self.base_path = base_path

    def extract_zip_file(self, zip_path, extract_dir):
        """
        ZIP 파일 압축 해제

        Args:
            zip_path: ZIP 파일 경로
            extract_dir: 압축 해제할 디렉토리

        Returns:
            list: 압축 해제된 파일 경로 리스트
        """
        extracted_files = []

        try:
            os.makedirs(extract_dir, exist_ok=True)

            with zipfile.ZipFile(zip_path, 'r') as zip_ref:
                # ZIP 파일 내 파일 목록
                file_list = zip_ref.namelist()
                logger.info(f"ZIP 파일 압축 해제 시작: {len(file_list)}개 파일")

                for file_name in file_list:
                    try:
                        # 압축 해제
                        zip_ref.extract(file_name, extract_dir)
                        extracted_path = os.path.join(extract_dir, file_name)

                        # 디렉토리가 아닌 파일만 추가
                        if os.path.isfile(extracted_path):
                            extracted_files.append(extracted_path)
                            logger.debug(f"압축 해제: {file_name}")

                    except Exception as e:
                        logger.error(f"파일 압축 해제 실패 ({file_name}): {e}")
                        continue

            logger.info(f"ZIP 압축 해제 완료: {len(extracted_files)}개 파일")

        except Exception as e:
            logger.error(f"ZIP 파일 처리 실패: {e}")

        return extracted_files

    def process_zip_files(self, file_list, temp_dir):
        """
        파일 목록에서 ZIP 파일을 찾아 압축 해제

        Args:
            file_list: 파일 경로 리스트
            temp_dir: 임시 디렉토리

        Returns:
            list: 업데이트된 파일 리스트 (ZIP 제거, 압축 해제된 파일 추가)
        """
        updated_files = []
        zip_files = []

        # ZIP 파일과 일반 파일 분리
        for file_path in file_list:
            if file_path.lower().endswith('.zip'):
                zip_files.append(file_path)
            else:
                updated_files.append(file_path)

        # ZIP 파일 압축 해제
        for zip_path in zip_files:
            try:
                # 압축 해제 디렉토리
                zip_name = os.path.splitext(os.path.basename(zip_path))[0]
                extract_dir = os.path.join(temp_dir, f"_extracted_{zip_name}")

                # 압축 해제
                extracted_files = self.extract_zip_file(zip_path, extract_dir)
                updated_files.extend(extracted_files)

                logger.info(f"ZIP 처리 완료: {os.path.basename(zip_path)} → {len(extracted_files)}개 파일")

            except Exception as e:
                logger.error(f"ZIP 파일 처리 오류 ({zip_path}): {e}")
                continue

        return updated_files

    def check_version_exists(self, folder_name):
        """
        폴더가 이미 존재하는지 확인하고 버전 번호 반환

        Args:
            folder_name: 폴더명

        Returns:
            tuple: (최종 폴더명, 버전 번호)
        """
        target_path = os.path.join(self.base_path, folder_name)

        # 폴더가 없으면 버전 없이 반환
        if not os.path.exists(target_path):
            return folder_name, 0

        # 버전 번호 찾기
        version = 1
        while True:
            version += 1
            versioned_name = f"{folder_name}{config.VERSION_FORMAT.format(version)}"
            versioned_path = os.path.join(self.base_path, versioned_name)

            if not os.path.exists(versioned_path):
                logger.info(f"중복 제출 감지: v{version}으로 저장")
                return versioned_name, version

            # 무한 루프 방지
            if version > 99:
                logger.error("버전 번호가 너무 많습니다")
                return None, -1

    def create_folder(self, folder_name):
        """
        폴더 생성 (중복 시 버전 관리)

        Args:
            folder_name: 생성할 폴더명

        Returns:
            str: 생성된 폴더 경로 또는 None
        """
        try:
            # 버전 확인
            final_folder_name, version = self.check_version_exists(folder_name)

            if final_folder_name is None:
                return None

            # 폴더 경로
            folder_path = os.path.join(self.base_path, final_folder_name)

            # 폴더 생성
            os.makedirs(folder_path, exist_ok=True)

            if version > 0:
                logger.info(f"재제출 폴더 생성: {final_folder_name}")
            else:
                logger.info(f"폴더 생성: {final_folder_name}")

            return folder_path

        except Exception as e:
            logger.error(f"폴더 생성 실패: {e}")
            return None

    def organize_files(self, file_list, target_folder):
        """
        파일을 대상 폴더로 이동/복사

        Args:
            file_list: 파일 경로 리스트
            target_folder: 대상 폴더 경로

        Returns:
            dict: 정리된 파일 정보
        """
        organized_files = {
            '신청서': [],
            '서약서': [],
            '동의서': [],
            '개요서': [],
            '작품파일': [],
            '기타': []
        }

        try:
            for file_path in file_list:
                try:
                    filename = os.path.basename(file_path)
                    file_ext = os.path.splitext(filename)[1].lower()

                    # 파일 분류
                    category = self.classify_file(filename)

                    # 대상 경로
                    dest_path = os.path.join(target_folder, filename)

                    # 중복 파일명 처리
                    if os.path.exists(dest_path):
                        base_name, ext = os.path.splitext(filename)
                        counter = 1
                        while os.path.exists(dest_path):
                            dest_path = os.path.join(target_folder, f"{base_name}_{counter}{ext}")
                            counter += 1

                    # 파일 이동
                    shutil.move(file_path, dest_path)
                    organized_files[category].append(dest_path)

                    logger.debug(f"파일 이동: {filename} → {category}")

                except Exception as e:
                    logger.error(f"파일 처리 실패 ({file_path}): {e}")
                    continue

            # 통계
            total_files = sum(len(files) for files in organized_files.values())
            logger.info(f"파일 정리 완료: 총 {total_files}개")

        except Exception as e:
            logger.error(f"파일 정리 실패: {e}")

        return organized_files

    def classify_file(self, filename):
        """
        파일명으로 파일 분류

        Args:
            filename: 파일명

        Returns:
            str: 분류 카테고리
        """
        filename_lower = filename.lower()

        # 신청서
        if '신청서' in filename_lower or 'application' in filename_lower:
            if filename_lower.endswith(('.xlsx', '.xls')):
                return '신청서'

        # 서약서
        if '서약서' in filename_lower or 'pledge' in filename_lower:
            return '서약서'

        # 동의서
        if '동의서' in filename_lower or '개인정보' in filename_lower or 'consent' in filename_lower:
            return '동의서'

        # 개요서
        if '개요서' in filename_lower or 'summary' in filename_lower or 'overview' in filename_lower:
            return '개요서'

        # 작품 파일 (파일명에 부문 키워드 포함 여부 확인)
        is_contest_file = (
            '문제해결능력부문' in filename_lower or
            '스토리텔링부문' in filename_lower or
            '수기부문' in filename_lower or
            'challenge' in filename_lower or
            'create' in filename_lower or
            'communicative' in filename_lower
        )

        if is_contest_file:
            # 문제해결능력부문: ppt, pptx
            if '문제해결능력부문' in filename_lower or 'challenge' in filename_lower:
                if filename_lower.endswith(('.ppt', '.pptx')):
                    return '작품파일'

            # 스토리텔링부문: 동영상 파일
            if '스토리텔링부문' in filename_lower or 'create' in filename_lower:
                if filename_lower.endswith(('.mov', '.avi', '.wmv', '.mp4')):
                    return '작품파일'

            # 수기부문: hwp, hwpx, pdf
            if '수기부문' in filename_lower or 'communicative' in filename_lower:
                if filename_lower.endswith(('.hwp', '.hwpx', '.pdf')):
                    return '작품파일'

        # 기타
        return '기타'

    def check_required_files(self, organized_files, has_naver_link=False):
        """
        필수 첨부파일 체크

        Args:
            organized_files: 분류된 파일 딕셔너리
            has_naver_link: 네이버 마이박스 링크 감지 여부 (bool)

        Returns:
            dict: 각 파일 유형별 Y/N 체크 결과
        """
        # 필수 파일 유형 정의
        required_types = {
            '신청서': ['신청서'],  # Excel
            '서약서': ['서약서'],  # PDF 또는 HWP
            '개인정보동의서': ['동의서'],  # PDF 또는 HWP
            '공모전출품작개요서': ['개요서'],  # PDF 또는 HWP
            '공모전작품': ['작품파일']  # 영상, PDF, PPT, HWP
        }

        check_results = {}

        for display_name, categories in required_types.items():
            has_file = False
            for category in categories:
                if organized_files.get(category) and len(organized_files[category]) > 0:
                    has_file = True
                    break

            # 네이버 마이박스 링크가 있으면 공모전작품은 Y 처리
            if display_name == '공모전작품' and has_naver_link:
                has_file = True
                logger.debug(f"필수 파일 체크 - {display_name}: Y (네이버 마이박스 링크 감지)")

            check_results[display_name] = 'Y' if has_file else 'N'
            logger.debug(f"필수 파일 체크 - {display_name}: {check_results[display_name]}")

        # 모든 파일이 있는지 확인
        all_complete = all(v == 'Y' for v in check_results.values())
        check_results['전체완료'] = all_complete

        logger.info(f"필수 파일 체크 완료: {check_results}")
        return check_results

    def cleanup_temp_dir(self, temp_dir):
        """임시 디렉토리 삭제"""
        try:
            if os.path.exists(temp_dir):
                shutil.rmtree(temp_dir)
                logger.info(f"임시 디렉토리 삭제: {temp_dir}")
        except Exception as e:
            logger.warning(f"임시 디렉토리 삭제 실패: {e}")


if __name__ == "__main__":
    # 테스트 코드
    import tempfile

    print("========== 파일 정리 모듈 테스트 ==========")

    # 임시 디렉토리 생성
    with tempfile.TemporaryDirectory() as temp_dir:
        print(f"임시 디렉토리: {temp_dir}")

        # 테스트 파일 생성
        test_files = [
            "신청서_공모전.xlsx",
            "서약서.pdf",
            "개인정보동의서.pdf",
            "작품개요서.hwp",
            "작품_PPT.pptx"
        ]

        for filename in test_files:
            file_path = os.path.join(temp_dir, filename)
            with open(file_path, 'w') as f:
                f.write("test")

        print(f"✓ 테스트 파일 생성: {len(test_files)}개")

        # FileOrganizer 테스트
        organizer = FileOrganizer(temp_dir)

        # 파일 분류 테스트
        print("\n[파일 분류 테스트]")
        for filename in test_files:
            category = organizer.classify_file(filename)
            print(f"  {filename} → {category}")

        # 폴더 생성 테스트
        print("\n[폴더 생성 테스트]")
        test_folder = "Challenge_장기현장실습_20210001_홍길동"
        folder_path = organizer.create_folder(test_folder)
        if folder_path:
            print(f"✓ 폴더 생성: {folder_path}")

            # 중복 제출 테스트
            folder_path_v2 = organizer.create_folder(test_folder)
            if folder_path_v2:
                print(f"✓ 재제출 폴더 생성: {folder_path_v2}")

    print("\n" + "=" * 50)
