"""
현장실습 공모전 신청서 자동 수집 시스템
메인 실행 스크립트

이 스크립트는 Outlook 메일에서 공모전 신청서를 자동으로 수집하고,
첨부파일을 정리하며, 데이터를 취합합니다.
"""

import os
import sys
import logging
from datetime import datetime

# 모듈 import
import config
from email_collector import OutlookEmailCollector
from excel_parser import ApplicationFormParser, find_excel_file
from file_organizer import FileOrganizer
from data_aggregator import DataAggregator
from notification import NotificationSystem
from email_sender import EmailSender

# 로깅 설정
config.ensure_directories()
logging.basicConfig(
    level=getattr(logging, config.LOG_LEVEL),
    format='%(asctime)s - %(levelname)s - %(message)s',
    handlers=[
        logging.FileHandler(config.LOG_FILE_PATH, encoding='utf-8'),
        logging.StreamHandler()
    ]
)
logger = logging.getLogger(__name__)


class ApplicationProcessor:
    """신청서 처리 메인 클래스"""

    def __init__(self):
        """초기화"""
        self.email_collector = OutlookEmailCollector()
        self.file_organizer = FileOrganizer(config.BASE_SAVE_PATH)
        self.data_aggregator = DataAggregator()
        self.notifier = NotificationSystem()
        self.email_sender = EmailSender()

        self.success_count = 0
        self.error_count = 0
        self.processed_applications = []

    def process_single_application(self, collected_email):
        """
        단일 신청서 처리

        Args:
            collected_email: 수집된 이메일 데이터

        Returns:
            bool: 처리 성공 여부
        """
        try:
            email_info = collected_email['email_info']
            temp_dir = collected_email['temp_dir']
            saved_files = collected_email['saved_files']
            has_naver_link = collected_email.get('has_naver_link', False)  # 네이버 마이박스 링크 여부
            message = collected_email['message']

            logger.info(f"=" * 60)
            logger.info(f"신청서 처리 시작: {email_info['subject']}")

            # 1. ZIP 파일 압축 해제 (설정에 따라)
            if config.AUTO_EXTRACT_ZIP:
                saved_files = self.file_organizer.process_zip_files(saved_files, temp_dir)
                logger.info(f"ZIP 압축 해제 완료: 총 {len(saved_files)}개 파일")

            # 2. Excel 파일 찾기
            excel_file = find_excel_file(temp_dir)
            if not excel_file:
                logger.error("신청서 Excel 파일을 찾을 수 없습니다")
                self.email_collector.move_to_error(message)
                self.notifier.notify_error(
                    "신청서 처리 실패",
                    f"Excel 파일 없음: {email_info['sender_name']}"
                )
                return False

            # 3. Excel 데이터 파싱
            parser = ApplicationFormParser(excel_file)
            data = parser.parse_all()

            if not data:
                logger.error("신청서 데이터 파싱 실패")
                self.email_collector.move_to_error(message)
                self.notifier.notify_error(
                    "신청서 처리 실패",
                    f"데이터 파싱 실패: {email_info['sender_name']}"
                )
                return False

            # 4. 폴더명 생성
            folder_name = parser.get_folder_name(data)
            if not folder_name:
                logger.error("폴더명 생성 실패")
                return False

            # 5. 폴더 생성 (중복 시 버전 관리)
            target_folder, version = self.file_organizer.check_version_exists(folder_name)

            if version > 1:
                # 재제출 알림
                representative = data.get('대표학생', {})
                self.notifier.notify_duplicate_submission(
                    representative.get('성명', 'Unknown'),
                    representative.get('학번', 'Unknown'),
                    version
                )

            final_folder_path = self.file_organizer.create_folder(target_folder if version > 0 else folder_name)

            if not final_folder_path:
                logger.error("폴더 생성 실패")
                return False

            # 6. 파일 정리
            organized_files = self.file_organizer.organize_files(saved_files, final_folder_path)

            logger.info(f"파일 정리 완료:")
            for category, files in organized_files.items():
                if files:
                    logger.info(f"  - {category}: {len(files)}개")

            # 7. 필수 파일 체크
            file_check_results = self.file_organizer.check_required_files(organized_files, has_naver_link)

            # 8. 데이터 취합 Excel에 추가
            self.data_aggregator.add_application_data(
                data, email_info, target_folder or folder_name, file_check_results, has_naver_link
            )

            # 9. 임시 디렉토리 삭제
            self.file_organizer.cleanup_temp_dir(temp_dir)

            # 10. 학생 정보 추출
            representative = data.get('대표학생', {})
            basic_info = data['기본정보']
            student_name = representative.get('성명', 'Unknown')
            student_email = representative.get('이메일', email_info.get('sender'))
            category = basic_info.get('참여_부문', 'Unknown')
            submission_time = email_info.get('received_time')
            if submission_time:
                submission_time = submission_time.strftime("%Y-%m-%d %H:%M:%S")
            else:
                submission_time = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

            # 11. 메일 이동 (자동 응답 메일 발송 비활성화)
            if not file_check_results.get('전체완료', False):
                # 필수 파일 누락 시 '오류' 폴더로 이동
                self.email_collector.move_to_error(message)
                logger.warning(f"필수 파일 누락으로 '오류' 폴더로 이동: {email_info['subject']}")

                # 서류 미비 안내 메일 발송 (비활성화)
                # missing_items = self.email_sender.get_missing_items_list(file_check_results)
                # self.email_sender.send_incomplete_email(
                #     student_email,
                #     student_name,
                #     category,
                #     submission_time,
                #     missing_items
                # )
                # logger.info(f"서류 미비 안내 메일 발송: {student_email}")
            else:
                # 모든 파일이 있으면 '완료' 폴더로 이동
                self.email_collector.move_to_completed(message)

                # 접수 완료 메일 발송 (비활성화)
                # self.email_sender.send_success_email(
                #     student_email,
                #     student_name,
                #     category,
                #     submission_time
                # )
                # logger.info(f"접수 완료 메일 발송: {student_email}")

            # 12. 데스크톱 알림
            self.notifier.notify_new_submission(
                student_name,
                representative.get('학번', 'Unknown'),
                category,
                target_folder or folder_name
            )

            # 처리 결과 저장
            self.processed_applications.append({
                'student_name': representative.get('성명'),
                'student_id': representative.get('학번'),
                'category': basic_info.get('참여_부문'),
                'folder': target_folder or folder_name,
                'version': version
            })

            logger.info(f"✓ 신청서 처리 완료: {representative.get('성명')}")
            self.success_count += 1
            return True

        except Exception as e:
            logger.error(f"신청서 처리 중 오류 발생: {e}", exc_info=True)
            self.error_count += 1

            # 메일을 오류 폴더로 이동
            message = collected_email.get('message')
            if message:
                self.email_collector.move_to_error(message)

            # 오류 알림
            self.notifier.notify_error(
                "신청서 처리 중 오류",
                f"{email_info.get('sender_name', 'Unknown')}: {str(e)}"
            )

            return False

    def run(self):
        """메인 실행 함수"""
        try:
            logger.info("=" * 70)
            logger.info("현장실습 공모전 신청서 자동 수집 시스템 시작")
            logger.info(f"실행 시간: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
            logger.info("=" * 70)

            # 1. 메일 수집
            logger.info("\n[1단계] 메일 수집 중...")
            collected_emails = self.email_collector.collect_emails()

            if not collected_emails:
                logger.info("처리할 메일이 없습니다.")
                return

            logger.info(f"수집된 메일: {len(collected_emails)}건")

            # 2. 각 신청서 처리
            logger.info("\n[2단계] 신청서 처리 중...")
            for i, collected_email in enumerate(collected_emails, 1):
                logger.info(f"\n진행률: {i}/{len(collected_emails)}")
                self.process_single_application(collected_email)

            # 3. 처리 결과 요약
            logger.info("\n" + "=" * 70)
            logger.info("처리 완료 요약")
            logger.info(f"  총 처리: {len(collected_emails)}건")
            logger.info(f"  성공: {self.success_count}건")
            logger.info(f"  실패: {self.error_count}건")

            if self.processed_applications:
                logger.info("\n처리된 신청서 목록:")
                for app in self.processed_applications:
                    version_info = f" (v{app['version']})" if app['version'] > 1 else ""
                    logger.info(f"  - {app['student_name']} ({app['student_id']}) - {app['category']}{version_info}")

            # 4. 배치 완료 알림
            if len(collected_emails) > 0:
                self.notifier.notify_batch_complete(
                    total_count=len(collected_emails),
                    success_count=self.success_count,
                    error_count=self.error_count
                )

            # 5. 취합 파일 정보
            total_submissions = self.data_aggregator.get_submission_count()
            logger.info(f"\n총 누적 제출 건수: {total_submissions}건")
            logger.info(f"취합 Excel: {self.data_aggregator.excel_path}")

            logger.info("=" * 70)

        except Exception as e:
            logger.error(f"시스템 오류 발생: {e}", exc_info=True)
            self.notifier.notify_error("시스템 오류", str(e))

        finally:
            # 리소스 정리
            self.data_aggregator.close()
            logger.info("\n시스템 종료\n")


def main():
    """메인 함수"""
    try:
        # 프로세서 생성 및 실행
        processor = ApplicationProcessor()
        processor.run()

    except KeyboardInterrupt:
        logger.info("\n사용자에 의해 중단되었습니다.")
        sys.exit(0)

    except Exception as e:
        logger.error(f"치명적 오류: {e}", exc_info=True)
        sys.exit(1)


if __name__ == "__main__":
    main()
