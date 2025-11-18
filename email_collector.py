"""
Outlook 메일 수집 모듈
pywin32를 사용하여 로컬 Outlook에서 메일을 수집합니다.
"""

import os
import win32com.client
from datetime import datetime
from pathlib import Path
import logging
import config

# 로깅 설정
logging.basicConfig(
    level=getattr(logging, config.LOG_LEVEL),
    format='%(asctime)s - %(levelname)s - %(message)s',
    handlers=[
        logging.FileHandler(config.LOG_FILE_PATH, encoding='utf-8'),
        logging.StreamHandler()
    ]
)
logger = logging.getLogger(__name__)


class OutlookEmailCollector:
    """Outlook에서 메일을 수집하는 클래스"""

    def __init__(self):
        """Outlook 연결 초기화"""
        try:
            self.outlook = win32com.client.Dispatch("Outlook.Application")
            self.namespace = self.outlook.GetNamespace("MAPI")
            logger.info("Outlook 연결 성공")
        except Exception as e:
            logger.error(f"Outlook 연결 실패: {e}")
            raise

    def get_inbox_folder(self, folder_name=None):
        """받은 편지함 폴더 가져오기 (uou_internship 계정 우선)"""
        try:
            # uou_internship 계정의 받은편지함 찾기
            folders = self.namespace.Folders
            for folder in folders:
                if 'uou_internship' in folder.Name.lower():
                    # 해당 계정의 받은편지함 찾기
                    for subfolder in folder.Folders:
                        if '받은' in subfolder.Name or 'Inbox' in subfolder.Name.lower():
                            logger.info(f"uou_internship 받은편지함 발견: {subfolder.Name}")
                            return subfolder

            # 못 찾으면 기본 받은편지함
            logger.warning("uou_internship 받은편지함을 찾지 못함, 기본 받은편지함 사용")
            return self.namespace.GetDefaultFolder(6)

        except Exception as e:
            logger.error(f"받은편지함 접근 실패: {e}")
            return None

    def get_or_create_folder(self, folder_path, use_uou_account=True):
        """
        폴더 가져오기 또는 생성 (중첩 폴더 지원)

        Args:
            folder_path: 폴더 경로 (예: "공모전 접수/공모전 신청")
            use_uou_account: True이면 uou_internship 계정의 받은편지함 사용
        """
        try:
            # 기본 폴더 선택
            if use_uou_account:
                # uou_internship 계정의 받은편지함 찾기
                root_folder = None
                folders = self.namespace.Folders
                for folder in folders:
                    if 'uou_internship' in folder.Name.lower():
                        # 해당 계정의 받은편지함 찾기
                        for subfolder in folder.Folders:
                            if '받은' in subfolder.Name or 'Inbox' in subfolder.Name.lower():
                                root_folder = subfolder
                                break
                        break

                if not root_folder:
                    logger.warning("uou_internship 받은편지함을 찾지 못함, 기본 받은편지함 사용")
                    root_folder = self.namespace.GetDefaultFolder(6)
            else:
                root_folder = self.namespace.GetDefaultFolder(6)

            # 경로 분리 (/ 또는 \ 지원)
            folder_names = folder_path.replace('\\', '/').split('/')

            current_folder = root_folder
            for folder_name in folder_names:
                folder_name = folder_name.strip()
                if not folder_name:
                    continue

                # 현재 레벨에서 폴더 찾기
                found = False
                for subfolder in current_folder.Folders:
                    if subfolder.Name == folder_name:
                        current_folder = subfolder
                        found = True
                        break

                # 없으면 새로 생성
                if not found:
                    current_folder = current_folder.Folders.Add(folder_name)
                    logger.info(f"폴더 생성: {folder_name}")

            logger.info(f"폴더 준비 완료: {folder_path}")
            return current_folder

        except Exception as e:
            logger.error(f"폴더 생성 실패: {e}")
            return None

    def check_subject_match(self, subject):
        """
        제목이 필터 조건에 맞는지 확인 (유연한 매칭)

        Args:
            subject: 메일 제목

        Returns:
            bool: 조건 충족 여부
        """
        subject_lower = subject.lower()

        # 필수 키워드 확인 (하나라도 있어야 함)
        has_required = any(keyword in subject_lower for keyword in
                          [kw.lower() for kw in config.EMAIL_REQUIRED_KEYWORDS])

        if not has_required:
            return False

        # 선호 키워드가 많이 포함될수록 더 관련성이 높음
        preferred_count = sum(1 for keyword in config.EMAIL_PREFERRED_KEYWORDS
                             if keyword.lower() in subject_lower)

        # 필수 키워드가 있고, 선호 키워드가 1개 이상 있으면 통과
        if preferred_count >= 1:
            logger.debug(f"제목 매칭 성공 (선호 키워드 {preferred_count}개): {subject}")
            return True

        # 필수 키워드만 있어도 일단 통과 (관대한 매칭)
        logger.debug(f"제목 매칭 (필수 키워드만): {subject}")
        return True

    def get_unprocessed_emails(self):
        """
        처리되지 않은 메일 가져오기 (유연한 제목 필터링)

        Returns:
            list: 메일 객체 리스트
        """
        try:
            inbox = self.get_inbox_folder(config.INBOX_FOLDER)
            if not inbox:
                return []

            messages = inbox.Items
            messages.Sort("[ReceivedTime]", True)  # 최신 순 정렬

            unprocessed_emails = []
            for message in messages:
                try:
                    # 제목 필터 확인 (유연한 매칭)
                    if not self.check_subject_match(message.Subject):
                        continue

                    # 첨부파일이 있는 메일만 처리
                    if message.Attachments.Count == 0:
                        continue

                    unprocessed_emails.append(message)

                    # 최대 처리 개수 확인
                    if len(unprocessed_emails) >= config.MAX_EMAILS_PER_RUN:
                        break

                except Exception as e:
                    logger.warning(f"메일 처리 중 오류 (건너뜀): {e}")
                    continue

            logger.info(f"처리 대상 메일 {len(unprocessed_emails)}개 발견")
            return unprocessed_emails

        except Exception as e:
            logger.error(f"메일 가져오기 실패: {e}")
            return []

    def save_attachments(self, message, save_dir):
        """
        메일의 첨부파일 저장 (일반 첨부파일 + 대용량 첨부파일)

        Args:
            message: Outlook 메일 객체
            save_dir: 저장할 디렉토리 경로

        Returns:
            tuple: (저장된 파일 경로 리스트, 네이버 마이박스 링크 감지 여부)
        """
        saved_files = []
        has_naver_link = False  # 네이버 마이박스 링크 감지 플래그

        try:
            # 저장 디렉토리 생성
            os.makedirs(save_dir, exist_ok=True)

            # 1. 일반 첨부파일 저장
            for attachment in message.Attachments:
                try:
                    # 파일명 가져오기
                    filename = attachment.FileName

                    # 확장자 확인
                    file_ext = os.path.splitext(filename)[1].lower()
                    if file_ext not in config.SUPPORTED_EXTENSIONS:
                        logger.warning(f"지원하지 않는 파일 형식: {filename}")
                        continue

                    # 파일 저장
                    file_path = os.path.join(save_dir, filename)

                    # 중복 파일 처리
                    if os.path.exists(file_path):
                        base_name, ext = os.path.splitext(filename)
                        counter = 1
                        while os.path.exists(file_path):
                            file_path = os.path.join(save_dir, f"{base_name}_{counter}{ext}")
                            counter += 1

                    attachment.SaveAsFile(file_path)
                    saved_files.append(file_path)
                    logger.info(f"첨부파일 저장: {filename}")

                except Exception as e:
                    logger.error(f"첨부파일 저장 실패 ({filename}): {e}")
                    continue

            # 2. 대용량 첨부파일 다운로드 링크 확인 및 처리
            try:
                # 메일 본문에서 대용량 첨부파일 링크 찾기
                body = message.Body
                html_body = message.HTMLBody if hasattr(message, 'HTMLBody') else ""

                # OneDrive/네이버 클라우드 링크 추출
                import re
                import urllib.request
                import urllib.parse

                # 링크 패턴 (OneDrive, 네이버 마이박스 등)
                link_patterns = [
                    r'https?://1drv\.ms/[^\s<>"]+',  # OneDrive 단축 링크
                    r'https?://[^\s<>"]*onedrive[^\s<>"]*',  # OneDrive 전체 링크
                    r'https?://[^\s<>"]*naver[^\s<>"]*mybox[^\s<>"]*',  # 네이버 마이박스
                    r'https?://[^\s<>"]*sharepoint[^\s<>"]*',  # SharePoint
                ]

                all_links = []
                for pattern in link_patterns:
                    all_links.extend(re.findall(pattern, body + html_body, re.IGNORECASE))

                if all_links:
                    logger.info(f"대용량 첨부파일 링크 {len(all_links)}개 감지됨")
                    for link in all_links:
                        # HTML 엔티티 디코딩
                        link = link.replace('&amp;', '&')
                        logger.info(f"  링크: {link}")

                        # 자동 다운로드 시도
                        try:
                            downloaded_file = self.download_from_link(link, save_dir)
                            if downloaded_file == 'NAVER_MYBOX':
                                # 네이버 마이박스 링크 감지
                                has_naver_link = True
                            elif downloaded_file:
                                saved_files.append(downloaded_file)
                                logger.info(f"대용량 파일 다운로드 성공: {os.path.basename(downloaded_file)}")
                        except Exception as e:
                            logger.warning(f"대용량 파일 다운로드 실패 ({link[:50]}...): {e}")
                            # 실패해도 계속 진행

            except Exception as e:
                logger.debug(f"대용량 첨부파일 링크 확인 중 오류: {e}")

        except Exception as e:
            logger.error(f"첨부파일 처리 실패: {e}")

        return saved_files, has_naver_link

    def download_from_link(self, url, save_dir):
        """
        URL에서 파일 다운로드 (대용량 첨부파일용)

        Args:
            url: 다운로드 URL
            save_dir: 저장 디렉토리

        Returns:
            str: 다운로드된 파일 경로 또는 None
        """
        import urllib.request
        import urllib.parse
        import tempfile
        import shutil

        try:
            # 네이버 마이박스 링크 처리
            if 'naver' in url and 'mybox' in url:
                logger.warning(f"네이버 마이박스 링크는 자동 다운로드 불가: {url}")
                logger.info("→ 수동으로 다운로드하여 폴더에 추가해주세요.")
                # 네이버는 로그인이 필요하고 직접 다운로드 링크를 제공하지 않음
                return 'NAVER_MYBOX'  # 네이버 마이박스 감지 표시

            # OneDrive 직접 다운로드 링크로 변환
            download_url = url

            # OneDrive 단축 링크 처리 (1drv.ms)
            if '1drv.ms' in url or 'onedrive' in url:
                try:
                    # URL 리다이렉트 따라가기
                    req = urllib.request.Request(url, headers={'User-Agent': 'Mozilla/5.0'})
                    with urllib.request.urlopen(req, timeout=10) as response:
                        final_url = response.geturl()

                        # OneDrive 다운로드 링크 생성
                        if 'onedrive' in final_url:
                            # ?download=1 파라미터 추가
                            if '?' in final_url:
                                download_url = final_url + '&download=1'
                            else:
                                download_url = final_url + '?download=1'
                        else:
                            download_url = final_url
                except Exception as e:
                    logger.warning(f"OneDrive 링크 변환 실패, 원본 URL 사용: {e}")

            # 파일 다운로드
            logger.info(f"다운로드 시도: {download_url[:80]}...")

            req = urllib.request.Request(download_url, headers={
                'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36'
            })

            with urllib.request.urlopen(req, timeout=120) as response:
                # Content-Disposition 헤더에서 파일명 추출
                filename = None
                content_disposition = response.headers.get('Content-Disposition')
                if content_disposition:
                    import re
                    matches = re.findall(r'filename[^;=\n]*=(([\'"]).*?\2|[^;\n]*)', content_disposition)
                    if matches:
                        filename = matches[0][0].strip('"\'')

                # 파일명이 없으면 URL에서 추출
                if not filename:
                    parsed_url = urllib.parse.urlparse(url)
                    filename = os.path.basename(parsed_url.path)
                    if not filename or filename == '':
                        filename = f"attachment_{datetime.now().strftime('%Y%m%d_%H%M%S')}.bin"

                # 한글 파일명 디코딩
                try:
                    filename = urllib.parse.unquote(filename)
                except:
                    pass

                # 저장 경로
                file_path = os.path.join(save_dir, filename)

                # 중복 파일 처리
                if os.path.exists(file_path):
                    base_name, ext = os.path.splitext(filename)
                    counter = 1
                    while os.path.exists(file_path):
                        file_path = os.path.join(save_dir, f"{base_name}_{counter}{ext}")
                        counter += 1

                # 파일 저장
                with open(file_path, 'wb') as f:
                    shutil.copyfileobj(response, f)

                logger.info(f"대용량 파일 다운로드 완료: {filename} ({os.path.getsize(file_path)} bytes)")
                return file_path

        except urllib.error.HTTPError as e:
            logger.error(f"HTTP 오류: {e.code} - {e.reason}")
            return None
        except urllib.error.URLError as e:
            logger.error(f"URL 오류: {e.reason}")
            return None
        except Exception as e:
            logger.error(f"다운로드 중 오류: {e}")
            return None

    def parse_email_subject(self, subject):
        """
        메일 제목에서 정보 추출 (유연한 파싱)

        지원 형식:
        1. [2025-하반기 현장실습 공모전 신청]_참가부문_학번_이름
        2. test_공모전신청서_참가부문_학번_이름
        3. 공모전_참가부문_학번_이름

        Returns:
            dict: 추출된 정보 (category, student_id, name) 또는 None
        """
        try:
            # [...]로 감싸진 부분 제거
            if ']_' in subject:
                info_part = subject.split(']_', 1)[1]
            else:
                # [ ]가 없으면 전체 제목에서 파싱 시도
                info_part = subject

            # 언더스코어로 분리
            parts = info_part.split('_')

            # 끝에서부터 역순으로 파싱 (이름_학번_부문 순서)
            # 마지막 3개 부분을 추출: ...부문_학번_이름
            if len(parts) >= 3:
                name = parts[-1].strip()  # 맨 끝: 이름
                student_id = parts[-2].strip()  # 끝에서 두번째: 학번
                category = parts[-3].strip()  # 끝에서 세번째: 부문

                # 학번 검증 (숫자 8자리)
                if not student_id.isdigit() or len(student_id) != 8:
                    # 학번 형식이 아니면 다시 순방향으로 시도
                    category = parts[0].strip()
                    student_id = parts[1].strip() if len(parts) > 1 else ""
                    name = parts[2].strip() if len(parts) > 2 else ""

                logger.info(f"제목 파싱 성공: 부문={category}, 학번={student_id}, 이름={name}")

                return {
                    'category': category,
                    'student_id': student_id,
                    'name': name
                }
            else:
                logger.warning(f"제목 형식이 올바르지 않음 (부분 개수 부족): {subject}")
                return None

        except Exception as e:
            logger.error(f"제목 파싱 실패: {e}")
            return None

    def get_email_info(self, message):
        """
        메일 정보 추출

        Returns:
            dict: 메일 정보
        """
        try:
            return {
                'subject': message.Subject,
                'sender': message.SenderEmailAddress,
                'sender_name': message.SenderName,
                'received_time': message.ReceivedTime,
                'body': message.Body,
                'attachment_count': message.Attachments.Count
            }
        except Exception as e:
            logger.error(f"메일 정보 추출 실패: {e}")
            return None

    def move_to_folder(self, message, folder_path, description=""):
        """
        메일을 지정된 폴더로 이동

        Args:
            message: 이동할 메일 객체
            folder_path: 대상 폴더 경로
            description: 로그용 설명
        """
        try:
            target_folder = self.get_or_create_folder(folder_path, use_uou_account=True)
            if target_folder:
                message.Move(target_folder)
                logger.info(f"메일 이동 완료: {folder_path} {description}")
                return True
            return False
        except Exception as e:
            logger.error(f"메일 이동 실패 ({folder_path}): {e}")
            return False

    def move_to_inbox_processing(self, message):
        """메일을 '공모전 접수/공모전 신청' 폴더로 이동"""
        return self.move_to_folder(message, config.FOLDER_INCOMING, "(처리 대기)")

    def move_to_completed(self, message):
        """메일을 '공모전 접수/공모전 취합' 폴더로 이동"""
        return self.move_to_folder(message, config.FOLDER_COMPLETED, "(처리 완료)")

    def move_to_error(self, message):
        """메일을 '공모전 접수/공모전 오류' 폴더로 이동"""
        return self.move_to_folder(message, config.FOLDER_ERROR, "(오류 발생)")

    def move_to_processed(self, message):
        """처리 완료된 메일을 폴더로 이동 (하위 호환성 유지)"""
        return self.move_to_completed(message)

    def collect_emails(self):
        """
        메일 수집 및 첨부파일 저장

        Returns:
            list: 수집된 메일 정보 리스트
        """
        collected_data = []

        try:
            # 미처리 메일 가져오기
            emails = self.get_unprocessed_emails()

            # 먼저 모든 메일을 '공모전 접수/공모전 신청' 폴더로 이동
            logger.info(f"메일 이동 시작: {len(emails)}개 메일을 '{config.FOLDER_INCOMING}'로 이동")
            moved_emails = []
            for message in emails:
                if self.move_to_inbox_processing(message):
                    moved_emails.append(message)

            logger.info(f"{len(moved_emails)}개 메일이 '{config.FOLDER_INCOMING}' 폴더로 이동됨")

            # 이동된 메일 처리
            for message in moved_emails:
                try:
                    # 메일 정보 추출
                    email_info = self.get_email_info(message)
                    if not email_info:
                        self.move_to_error(message)
                        continue

                    # 제목에서 정보 파싱
                    parsed_info = self.parse_email_subject(email_info['subject'])
                    if not parsed_info:
                        logger.warning(f"제목 파싱 실패: {email_info['subject']}")
                        self.move_to_error(message)
                        continue

                    # 임시 저장 디렉토리 생성
                    temp_dir = os.path.join(
                        config.BASE_SAVE_PATH,
                        "_temp",
                        f"{parsed_info['student_id']}_{parsed_info['name']}"
                    )

                    # 첨부파일 저장
                    saved_files, has_naver_link = self.save_attachments(message, temp_dir)

                    if saved_files:
                        # 수집 데이터 저장
                        collected_data.append({
                            'email_info': email_info,
                            'parsed_info': parsed_info,
                            'temp_dir': temp_dir,
                            'saved_files': saved_files,
                            'has_naver_link': has_naver_link,  # 네이버 마이박스 링크 감지 여부 추가
                            'message': message
                        })

                        logger.info(f"메일 수집 완료: {parsed_info['name']} ({len(saved_files)}개 파일)")
                    else:
                        logger.warning(f"첨부파일 없음: {email_info['subject']}")
                        self.move_to_error(message)

                except Exception as e:
                    logger.error(f"메일 처리 중 오류: {e}")
                    self.move_to_error(message)
                    continue

            logger.info(f"총 {len(collected_data)}개 메일 수집 완료")

        except Exception as e:
            logger.error(f"메일 수집 실패: {e}")

        return collected_data


if __name__ == "__main__":
    # 테스트 코드
    print("========== Outlook 메일 수집 테스트 ==========")

    try:
        collector = OutlookEmailCollector()
        print("✓ Outlook 연결 성공")

        # 받은편지함 확인
        inbox = collector.get_inbox_folder()
        if inbox:
            print(f"✓ 받은편지함: {inbox.Name}")
            print(f"  총 메일 수: {inbox.Items.Count}")

        # 메일 수집 테스트
        print("\n미처리 메일 검색 중...")
        print(f"필수 키워드: {', '.join(config.EMAIL_REQUIRED_KEYWORDS)}")
        print(f"선호 키워드: {', '.join(config.EMAIL_PREFERRED_KEYWORDS[:3])}...")
        emails = collector.get_unprocessed_emails()
        print(f"✓ 처리 대상 메일: {len(emails)}개")

        if emails:
            print("\n첫 번째 메일 정보:")
            first_email = emails[0]
            info = collector.get_email_info(first_email)
            print(f"  제목: {info['subject']}")
            print(f"  발신자: {info['sender_name']} ({info['sender']})")
            print(f"  수신시간: {info['received_time']}")
            print(f"  첨부파일: {info['attachment_count']}개")

            parsed = collector.parse_email_subject(info['subject'])
            if parsed:
                print(f"  파싱 결과: {parsed}")

    except Exception as e:
        print(f"✗ 오류 발생: {e}")

    print("\n" + "=" * 50)
