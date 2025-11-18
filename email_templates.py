"""
HTML 이메일 템플릿
심플하고 모던한 디자인의 이메일 템플릿
"""


def get_success_email_html(student_name, category, submission_time, sender_email):
    """
    접수 완료 HTML 이메일 템플릿

    Args:
        student_name: 학생 이름
        category: 참가 부문
        submission_time: 접수 시간
        sender_email: 발신 이메일

    Returns:
        str: HTML 형식의 이메일 본문
    """
    return f"""
<!DOCTYPE html>
<html lang="ko">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <style>
        body {{
            margin: 0;
            padding: 0;
            font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, 'Helvetica Neue', Arial, sans-serif;
            background-color: #f5f5f5;
        }}
        .container {{
            max-width: 600px;
            margin: 40px auto;
            background-color: #ffffff;
            border-radius: 12px;
            overflow: hidden;
            box-shadow: 0 4px 6px rgba(0, 0, 0, 0.1);
        }}
        .header {{
            background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
            color: white;
            padding: 40px 30px;
            text-align: center;
        }}
        .header h1 {{
            margin: 0;
            font-size: 24px;
            font-weight: 600;
        }}
        .header .icon {{
            font-size: 48px;
            margin-bottom: 16px;
        }}
        .content {{
            padding: 40px 30px;
        }}
        .greeting {{
            font-size: 18px;
            color: #333;
            margin-bottom: 24px;
            line-height: 1.6;
        }}
        .status-badge {{
            display: inline-block;
            background-color: #10b981;
            color: white;
            padding: 8px 16px;
            border-radius: 20px;
            font-size: 14px;
            font-weight: 600;
            margin-bottom: 24px;
        }}
        .info-box {{
            background-color: #f9fafb;
            border-left: 4px solid #667eea;
            padding: 20px;
            margin-bottom: 24px;
            border-radius: 8px;
        }}
        .info-item {{
            display: flex;
            padding: 8px 0;
            font-size: 15px;
        }}
        .info-label {{
            color: #6b7280;
            min-width: 100px;
            font-weight: 500;
        }}
        .info-value {{
            color: #111827;
            font-weight: 600;
        }}
        .checklist {{
            background-color: #ecfdf5;
            border-radius: 8px;
            padding: 24px;
            margin-bottom: 24px;
        }}
        .checklist-title {{
            font-size: 16px;
            font-weight: 600;
            color: #065f46;
            margin-bottom: 16px;
        }}
        .checklist-item {{
            display: flex;
            align-items: center;
            padding: 8px 0;
            color: #047857;
            font-size: 15px;
        }}
        .checklist-item::before {{
            content: "✓";
            display: inline-block;
            width: 24px;
            height: 24px;
            background-color: #10b981;
            color: white;
            border-radius: 50%;
            text-align: center;
            line-height: 24px;
            margin-right: 12px;
            font-weight: bold;
        }}
        .notice-box {{
            background-color: #fef3c7;
            border-left: 4px solid #f59e0b;
            padding: 20px;
            margin-bottom: 24px;
            border-radius: 8px;
        }}
        .notice-title {{
            font-size: 16px;
            font-weight: 600;
            color: #92400e;
            margin-bottom: 12px;
            display: flex;
            align-items: center;
        }}
        .notice-title::before {{
            content: "📅";
            margin-right: 8px;
            font-size: 20px;
        }}
        .notice-content {{
            color: #78350f;
            font-size: 14px;
            line-height: 1.6;
        }}
        .footer {{
            background-color: #f9fafb;
            padding: 30px;
            text-align: center;
            border-top: 1px solid #e5e7eb;
        }}
        .footer-title {{
            font-size: 16px;
            font-weight: 600;
            color: #374151;
            margin-bottom: 12px;
        }}
        .contact-info {{
            color: #6b7280;
            font-size: 14px;
            line-height: 1.8;
        }}
        .contact-info a {{
            color: #667eea;
            text-decoration: none;
        }}
        .divider {{
            height: 1px;
            background-color: #e5e7eb;
            margin: 24px 0;
        }}
    </style>
</head>
<body>
    <div class="container">
        <div class="header">
            <div class="icon">✓</div>
            <h1>신청서 접수 완료</h1>
        </div>

        <div class="content">
            <div class="greeting">
                안녕하세요, <strong>{student_name}</strong> 학생.<br>
                2025학년도 하반기 현장실습 공모전 신청서가 정상적으로 접수되었습니다.
            </div>

            <div class="status-badge">✓ 접수 완료</div>

            <div class="info-box">
                <div class="info-item">
                    <span class="info-label">신청자</span>
                    <span class="info-value">{student_name}</span>
                </div>
                <div class="info-item">
                    <span class="info-label">참가 부문</span>
                    <span class="info-value">{category}</span>
                </div>
                <div class="info-item">
                    <span class="info-label">접수 일시</span>
                    <span class="info-value">{submission_time}</span>
                </div>
            </div>

            <div class="checklist">
                <div class="checklist-title">제출 서류</div>
                <div class="checklist-item">신청서</div>
                <div class="checklist-item">서약서</div>
                <div class="checklist-item">개인정보 동의서</div>
                <div class="checklist-item">공모전 출품작 개요서</div>
                <div class="checklist-item">공모전 작품 파일</div>
            </div>

            <div class="notice-box">
                <div class="notice-title">본선 진출 안내</div>
                <div class="notice-content">
                    내부심사 후, 본선 진출 여부를 <strong>11/21(금)</strong>까지 전달드리겠습니다.<br>
                    <strong>내부심사 기간:</strong> 11/17(월) ~ 11/21(금)
                </div>
            </div>

            <div style="color: #6b7280; font-size: 14px; text-align: center; padding: 20px 0;">
                문의사항이 있으시면 현장실습지원센터로 연락 주시기 바랍니다.<br>
                감사합니다.
            </div>
        </div>

        <div class="footer">
            <div class="footer-title">울산대학교 현장실습지원센터</div>
            <div class="contact-info">
                이메일: <a href="mailto:{sender_email}">{sender_email}</a><br>
                전화: 052-259-1353 / 1136
            </div>
        </div>
    </div>
</body>
</html>
"""


def get_incomplete_email_html(student_name, category, submission_time, missing_items, sender_email):
    """
    서류 미비 안내 HTML 이메일 템플릿

    Args:
        student_name: 학생 이름
        category: 참가 부문
        submission_time: 접수 시간
        missing_items: 누락된 서류 리스트
        sender_email: 발신 이메일

    Returns:
        str: HTML 형식의 이메일 본문
    """
    # 누락 항목 HTML 생성
    missing_html = "".join([f'<div class="missing-item">{item}</div>' for item in missing_items])

    return f"""
<!DOCTYPE html>
<html lang="ko">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <style>
        body {{
            margin: 0;
            padding: 0;
            font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, 'Helvetica Neue', Arial, sans-serif;
            background-color: #f5f5f5;
        }}
        .container {{
            max-width: 600px;
            margin: 40px auto;
            background-color: #ffffff;
            border-radius: 12px;
            overflow: hidden;
            box-shadow: 0 4px 6px rgba(0, 0, 0, 0.1);
        }}
        .header {{
            background: linear-gradient(135deg, #f59e0b 0%, #dc2626 100%);
            color: white;
            padding: 40px 30px;
            text-align: center;
        }}
        .header h1 {{
            margin: 0;
            font-size: 24px;
            font-weight: 600;
        }}
        .header .icon {{
            font-size: 48px;
            margin-bottom: 16px;
        }}
        .content {{
            padding: 40px 30px;
        }}
        .greeting {{
            font-size: 18px;
            color: #333;
            margin-bottom: 24px;
            line-height: 1.6;
        }}
        .status-badge {{
            display: inline-block;
            background-color: #ef4444;
            color: white;
            padding: 8px 16px;
            border-radius: 20px;
            font-size: 14px;
            font-weight: 600;
            margin-bottom: 24px;
        }}
        .info-box {{
            background-color: #f9fafb;
            border-left: 4px solid #f59e0b;
            padding: 20px;
            margin-bottom: 24px;
            border-radius: 8px;
        }}
        .info-item {{
            display: flex;
            padding: 8px 0;
            font-size: 15px;
        }}
        .info-label {{
            color: #6b7280;
            min-width: 100px;
            font-weight: 500;
        }}
        .info-value {{
            color: #111827;
            font-weight: 600;
        }}
        .alert-box {{
            background-color: #fef2f2;
            border-left: 4px solid #ef4444;
            padding: 24px;
            margin-bottom: 24px;
            border-radius: 8px;
        }}
        .alert-title {{
            font-size: 16px;
            font-weight: 600;
            color: #991b1b;
            margin-bottom: 16px;
            display: flex;
            align-items: center;
        }}
        .alert-title::before {{
            content: "⚠️";
            margin-right: 8px;
            font-size: 20px;
        }}
        .missing-item {{
            display: flex;
            align-items: center;
            padding: 8px 0;
            color: #dc2626;
            font-size: 15px;
            font-weight: 500;
        }}
        .missing-item::before {{
            content: "✗";
            display: inline-block;
            width: 24px;
            height: 24px;
            background-color: #ef4444;
            color: white;
            border-radius: 50%;
            text-align: center;
            line-height: 24px;
            margin-right: 12px;
            font-weight: bold;
        }}
        .info-box-blue {{
            background-color: #eff6ff;
            border-left: 4px solid #3b82f6;
            padding: 20px;
            margin-bottom: 24px;
            border-radius: 8px;
        }}
        .info-box-blue-title {{
            font-size: 16px;
            font-weight: 600;
            color: #1e40af;
            margin-bottom: 12px;
            display: flex;
            align-items: center;
        }}
        .info-box-blue-title::before {{
            content: "📧";
            margin-right: 8px;
            font-size: 20px;
        }}
        .step-list {{
            list-style: none;
            padding: 0;
            margin: 12px 0;
        }}
        .step-list li {{
            color: #1e40af;
            font-size: 14px;
            padding: 6px 0;
            line-height: 1.6;
        }}
        .step-list li::before {{
            content: "▸";
            color: #3b82f6;
            font-weight: bold;
            margin-right: 8px;
        }}
        .note {{
            background-color: #fef3c7;
            padding: 12px 16px;
            border-radius: 6px;
            color: #92400e;
            font-size: 13px;
            margin-top: 12px;
        }}
        .footer {{
            background-color: #f9fafb;
            padding: 30px;
            text-align: center;
            border-top: 1px solid #e5e7eb;
        }}
        .footer-title {{
            font-size: 16px;
            font-weight: 600;
            color: #374151;
            margin-bottom: 12px;
        }}
        .contact-info {{
            color: #6b7280;
            font-size: 14px;
            line-height: 1.8;
        }}
        .contact-info a {{
            color: #3b82f6;
            text-decoration: none;
        }}
    </style>
</head>
<body>
    <div class="container">
        <div class="header">
            <div class="icon">⚠️</div>
            <h1>신청서 서류 미비 안내</h1>
        </div>

        <div class="content">
            <div class="greeting">
                안녕하세요, <strong>{student_name}</strong> 학생.<br>
                2025학년도 하반기 현장실습 공모전 신청서가 접수되었으나,<br>
                일부 필수 서류가 누락되어 안내드립니다.
            </div>

            <div class="status-badge">⚠️ 서류 미비</div>

            <div class="info-box">
                <div class="info-item">
                    <span class="info-label">신청자</span>
                    <span class="info-value">{student_name}</span>
                </div>
                <div class="info-item">
                    <span class="info-label">참가 부문</span>
                    <span class="info-value">{category}</span>
                </div>
                <div class="info-item">
                    <span class="info-label">접수 일시</span>
                    <span class="info-value">{submission_time}</span>
                </div>
            </div>

            <div class="alert-box">
                <div class="alert-title">누락된 서류</div>
                {missing_html}
                <div style="margin-top: 16px; color: #991b1b; font-size: 14px;">
                    위 서류를 확인하시어 다시 제출해 주시기 바랍니다.
                </div>
            </div>

            <div class="info-box-blue">
                <div class="info-box-blue-title">재제출 방법</div>
                <ul class="step-list">
                    <li>누락된 서류를 준비합니다.</li>
                    <li>이메일 제목: [2025-하반기 현장실습 공모전 신청]_부문_학번_이름</li>
                    <li>모든 서류를 첨부하여 {sender_email}로 발송</li>
                </ul>
                <div class="note">
                    ※ 재제출 시 모든 서류를 다시 첨부해 주세요.
                </div>
            </div>

            <div style="color: #6b7280; font-size: 14px; text-align: center; padding: 20px 0;">
                문의사항이 있으시면 현장실습지원센터로 연락 주시기 바랍니다.<br>
                감사합니다.
            </div>
        </div>

        <div class="footer">
            <div class="footer-title">울산대학교 현장실습지원센터</div>
            <div class="contact-info">
                이메일: <a href="mailto:{sender_email}">{sender_email}</a><br>
                전화: 052-259-1353 / 1136
            </div>
        </div>
    </div>
</body>
</html>
"""


if __name__ == "__main__":
    # HTML 템플릿 미리보기 생성
    print("HTML 이메일 템플릿 생성 중...")

    # 테스트 데이터
    test_name = "홍길동"
    test_category = "문제해결능력부문(Challenge)"
    test_time = "2025-11-11 14:30:25"
    test_email = "uou_internship@mail.ulsan.ac.kr"

    # 1. 접수 완료 이메일 HTML 파일로 저장
    success_html = get_success_email_html(test_name, test_category, test_time, test_email)
    with open("preview_success_email.html", "w", encoding="utf-8") as f:
        f.write(success_html)
    print("✓ 접수 완료 이메일 미리보기: preview_success_email.html")

    # 2. 서류 미비 이메일 HTML 파일로 저장
    test_missing = ["공모전 작품 파일", "서약서"]
    incomplete_html = get_incomplete_email_html(test_name, test_category, test_time, test_missing, test_email)
    with open("preview_incomplete_email.html", "w", encoding="utf-8") as f:
        f.write(incomplete_html)
    print("✓ 서류 미비 이메일 미리보기: preview_incomplete_email.html")

    print("\n생성된 HTML 파일을 브라우저로 열어 확인하세요!")
