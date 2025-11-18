"""
알림 시스템 모듈
데스크톱 알림 및 Teams 알림을 전송합니다.
"""

import logging
from plyer import notification
import pymsteams
import config

logger = logging.getLogger(__name__)


class NotificationSystem:
    """알림 시스템 클래스"""

    def __init__(self):
        """초기화"""
        self.desktop_enabled = config.USE_DESKTOP_NOTIFICATION
        self.teams_enabled = config.USE_TEAMS_NOTIFICATION and config.TEAMS_WEBHOOK_URL

    def send_desktop_notification(self, title, message, timeout=10):
        """
        데스크톱 알림 전송

        Args:
            title: 알림 제목
            message: 알림 내용
            timeout: 알림 표시 시간 (초)
        """
        if not self.desktop_enabled:
            return

        try:
            notification.notify(
                title=title,
                message=message,
                app_name="현장실습 공모전 자동수집",
                timeout=timeout
            )
            logger.info(f"데스크톱 알림 전송: {title}")

        except Exception as e:
            logger.error(f"데스크톱 알림 전송 실패: {e}")

    def send_teams_notification(self, title, message, color="0078D4", facts=None):
        """
        Teams 알림 전송

        Args:
            title: 알림 제목
            message: 알림 내용
            color: 카드 색상 (hex)
            facts: 추가 정보 (dict)
        """
        if not self.teams_enabled:
            return

        try:
            # Teams 메시지 카드 생성
            teams_message = pymsteams.connectorcard(config.TEAMS_WEBHOOK_URL)
            teams_message.title(title)
            teams_message.text(message)
            teams_message.color(color)

            # 추가 정보 섹션
            if facts:
                section = pymsteams.cardsection()
                for key, value in facts.items():
                    section.addFact(key, value)
                teams_message.addSection(section)

            # 전송
            teams_message.send()
            logger.info(f"Teams 알림 전송: {title}")

        except Exception as e:
            logger.error(f"Teams 알림 전송 실패: {e}")

    def notify_new_submission(self, student_name, student_id, category, folder_name):
        """
        신규 제출 알림

        Args:
            student_name: 학생 이름
            student_id: 학번
            category: 참가 부문
            folder_name: 생성된 폴더명
        """
        # 데스크톱 알림
        title = "새로운 공모전 신청서 접수"
        message = f"{student_name} ({student_id})\n{category}"

        self.send_desktop_notification(title, message)

        # Teams 알림
        teams_title = "🎯 새로운 공모전 신청서 접수"
        teams_message = f"**{student_name}** 학생의 신청서가 접수되었습니다."

        facts = {
            "학생": f"{student_name} ({student_id})",
            "참가부문": category,
            "폴더": folder_name
        }

        self.send_teams_notification(teams_title, teams_message, color="00FF00", facts=facts)

    def notify_error(self, error_title, error_message):
        """
        오류 알림

        Args:
            error_title: 오류 제목
            error_message: 오류 내용
        """
        # 데스크톱 알림
        self.send_desktop_notification(
            title=f"⚠️ {error_title}",
            message=error_message,
            timeout=15
        )

        # Teams 알림
        teams_title = f"⚠️ 오류 발생: {error_title}"

        self.send_teams_notification(teams_title, error_message, color="FF0000")

    def notify_batch_complete(self, total_count, success_count, error_count):
        """
        배치 처리 완료 알림

        Args:
            total_count: 총 처리 건수
            success_count: 성공 건수
            error_count: 실패 건수
        """
        # 데스크톱 알림
        title = "공모전 신청서 처리 완료"
        message = f"총 {total_count}건 처리\n성공: {success_count}건, 실패: {error_count}건"

        self.send_desktop_notification(title, message)

        # Teams 알림
        if total_count > 0:
            teams_title = "✅ 공모전 신청서 처리 완료"
            teams_message = f"{total_count}건의 신청서 처리가 완료되었습니다."

            facts = {
                "총 처리": f"{total_count}건",
                "성공": f"{success_count}건",
                "실패": f"{error_count}건" if error_count > 0 else "0건"
            }

            color = "FFA500" if error_count > 0 else "00FF00"

            self.send_teams_notification(teams_title, teams_message, color=color, facts=facts)

    def notify_duplicate_submission(self, student_name, student_id, version):
        """
        중복 제출 알림

        Args:
            student_name: 학생 이름
            student_id: 학번
            version: 버전 번호
        """
        # 데스크톱 알림
        title = "재제출 감지"
        message = f"{student_name} ({student_id})\nv{version}으로 저장됨"

        self.send_desktop_notification(title, message)

        # Teams 알림
        teams_title = "🔄 재제출 감지"
        teams_message = f"**{student_name}** 학생이 신청서를 재제출했습니다."

        facts = {
            "학생": f"{student_name} ({student_id})",
            "버전": f"v{version}"
        }

        self.send_teams_notification(teams_title, teams_message, color="FFA500", facts=facts)


if __name__ == "__main__":
    # 테스트 코드
    print("========== 알림 시스템 테스트 ==========")

    notifier = NotificationSystem()
    print(f"데스크톱 알림: {'활성화' if notifier.desktop_enabled else '비활성화'}")
    print(f"Teams 알림: {'활성화' if notifier.teams_enabled else '비활성화'}")

    # 테스트 알림
    print("\n신규 제출 알림 테스트...")
    notifier.notify_new_submission(
        student_name="홍길동",
        student_id="20210001",
        category="Challenge (문제해결능력부문)",
        folder_name="Challenge_장기현장실습_20210001_홍길동"
    )

    print("\n배치 처리 완료 알림 테스트...")
    notifier.notify_batch_complete(
        total_count=5,
        success_count=4,
        error_count=1
    )

    print("\n재제출 알림 테스트...")
    notifier.notify_duplicate_submission(
        student_name="김철수",
        student_id="20210002",
        version=2
    )

    print("\n✓ 알림 테스트 완료")
    print("=" * 50)
