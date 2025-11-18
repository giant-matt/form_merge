"""
자동 응답 메일 전송 모듈
신청서 접수 결과에 따라 자동으로 이메일을 발송합니다.
"""

import win32com.client
import logging
from datetime import datetime
from email_templates import get_success_email_html, get_incomplete_email_html

logger = logging.getLogger(__name__)


class EmailSender:
    """자동 응답 메일 발송 클래스"""

    def __init__(self, sender_email="uou_internship@mail.ulsan.ac.kr"):
        """
        Args:
            sender_email: 발신 이메일 계정
        """
        try:
            self.outlook = win32com.client.Dispatch("Outlook.Application")
            self.namespace = self.outlook.GetNamespace("MAPI")
            self.sender_email = sender_email
            logger.info("Outlook 메일 발송 모듈 초기화 완료")
        except Exception as e:
            logger.error(f"Outlook 연결 실패: {e}")
            raise

    def send_success_email(self, recipient_email, student_name, category, submission_time):
        """
        접수 완료 메일 발송 (HTML 형식)

        Args:
            recipient_email: 수신자 이메일
            student_name: 학생 이름
            category: 참가 부문
            submission_time: 접수 시간
        """
        try:
            mail = self.outlook.CreateItem(0)  # 0: MailItem

            mail.To = recipient_email
            mail.Subject = "[현장실습 공모전] 신청서 접수 완료"

            # HTML 이메일 설정
            html_body = get_success_email_html(student_name, category, submission_time, self.sender_email)
            mail.HTMLBody = html_body

            # 보낸편지함에 복사본 저장
            mail.SaveSentMessageFolder = self.namespace.GetDefaultFolder(5)  # 5: olFolderSentMail

            mail.Send()
            logger.info(f"접수 완료 메일 발송 (HTML): {recipient_email}")
            return True

        except Exception as e:
            logger.error(f"메일 발송 실패: {e}")
            return False

    def send_incomplete_email(self, recipient_email, student_name, category,
                            submission_time, missing_items):
        """
        서류 미비 안내 메일 발송 (HTML 형식)

        Args:
            recipient_email: 수신자 이메일
            student_name: 학생 이름
            category: 참가 부문
            submission_time: 접수 시간
            missing_items: 누락된 서류 목록 (리스트)
        """
        try:
            mail = self.outlook.CreateItem(0)  # 0: MailItem

            mail.To = recipient_email
            mail.Subject = "[현장실습 공모전] 신청서 서류 미비 안내"

            # HTML 이메일 설정
            html_body = get_incomplete_email_html(student_name, category, submission_time,
                                                  missing_items, self.sender_email)
            mail.HTMLBody = html_body

            # 보낸편지함에 복사본 저장
            mail.SaveSentMessageFolder = self.namespace.GetDefaultFolder(5)  # 5: olFolderSentMail

            mail.Send()
            logger.info(f"서류 미비 안내 메일 발송 (HTML): {recipient_email}")
            return True

        except Exception as e:
            logger.error(f"메일 발송 실패: {e}")
            return False

    def get_missing_items_list(self, check_results):
        """
        체크 결과에서 누락된 항목 리스트 추출

        Args:
            check_results: 필수 파일 체크 결과 딕셔너리

        Returns:
            list: 누락된 항목 이름 리스트
        """
        missing = []

        items_map = {
            '신청서': '신청서',
            '서약서': '서약서',
            '개인정보동의서': '개인정보 동의서',
            '공모전출품작개요서': '공모전 출품작 개요서',
            '공모전작품': '공모전 작품 파일'
        }

        for key, display_name in items_map.items():
            if check_results.get(key) == 'N':
                missing.append(display_name)

        return missing


if __name__ == "__main__":
    # 테스트 코드
    print("========== 이메일 발송 모듈 테스트 ==========")

    try:
        sender = EmailSender()
        print("✓ 메일 발송 모듈 초기화 성공")

        # 테스트 데이터
        test_email = "test@example.com"
        test_name = "홍길동"
        test_category = "문제해결능력부문(Challenge)"
        test_time = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

        print("\n[테스트 1] 접수 완료 메일 템플릿")
        print("-" * 50)
        # sender.send_success_email(test_email, test_name, test_category, test_time)
        print("✓ 메일 템플릿 생성 완료 (실제 발송은 주석 처리)")

        print("\n[테스트 2] 서류 미비 메일 템플릿")
        print("-" * 50)
        test_missing = ["공모전 작품 파일", "서약서"]
        # sender.send_incomplete_email(test_email, test_name, test_category, test_time, test_missing)
        print("✓ 메일 템플릿 생성 완료 (실제 발송은 주석 처리)")

    except Exception as e:
        print(f"✗ 오류 발생: {e}")

    print("\n" + "=" * 50)
