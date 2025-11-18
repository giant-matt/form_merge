"""
취합 Excel에서 접수 완료/서류 미비 명단을 추출하여 HTML 이메일 템플릿 생성
"""

import openpyxl
from datetime import datetime
import config
from email_templates import get_success_email_html, get_incomplete_email_html


def read_excel_data():
    """
    취합 Excel에서 데이터 읽기

    Returns:
        tuple: (접수 완료 리스트, 서류 미비 리스트)
    """
    excel_path = config.BASE_SAVE_PATH + '\\' + config.AGGREGATED_EXCEL_NAME

    try:
        workbook = openpyxl.load_workbook(excel_path)
        sheet = workbook.active

        success_list = []  # 접수 완료 (모든 서류 Y)
        incomplete_list = []  # 서류 미비 (하나라도 N)

        # 헤더 확인 (1행 건너뛰기)
        for row_num in range(2, sheet.max_row + 1):
            row = sheet[row_num]

            # 데이터 추출
            student_name = row[12].value  # M열: 대표학생_성명
            student_email = row[17].value  # R열: 대표학생_이메일
            category = row[3].value  # D열: 참여부문
            submission_time = row[1].value  # B열: 접수일시

            # 필수 서류 체크
            doc_application = row[20].value  # U열: 신청서
            doc_pledge = row[21].value  # V열: 서약서
            doc_consent = row[22].value  # W열: 개인정보동의서
            doc_summary = row[23].value  # X열: 공모전출품작개요서
            doc_work = row[24].value  # Y열: 공모전작품

            # 시간 포맷팅
            if isinstance(submission_time, datetime):
                submission_time_str = submission_time.strftime("%Y-%m-%d %H:%M:%S")
            else:
                submission_time_str = str(submission_time) if submission_time else ""

            # 누락된 서류 확인
            missing_docs = []
            if doc_application != 'Y':
                missing_docs.append('현장실습 공모전 신청서')
            if doc_pledge != 'Y':
                missing_docs.append('서약서')
            if doc_consent != 'Y':
                missing_docs.append('개인정보 제공 및 수집이용 동의서')
            if doc_summary != 'Y':
                missing_docs.append('공모전 출품작 개요서')
            if doc_work != 'Y':
                missing_docs.append('공모전 작품 파일')

            student_info = {
                'name': student_name,
                'email': student_email,
                'category': category,
                'submission_time': submission_time_str,
                'missing_docs': missing_docs
            }

            # 분류
            if len(missing_docs) == 0:
                success_list.append(student_info)
            else:
                incomplete_list.append(student_info)

        workbook.close()
        return success_list, incomplete_list

    except FileNotFoundError:
        print(f"❌ 취합 Excel 파일을 찾을 수 없습니다: {excel_path}")
        return [], []
    except Exception as e:
        print(f"❌ Excel 파일 읽기 실패: {e}")
        return [], []


def generate_html_templates():
    """HTML 이메일 템플릿 생성"""

    print("=" * 60)
    print("📧 이메일 템플릿 생성 시작")
    print("=" * 60)
    print()

    # 1. Excel에서 데이터 읽기
    print("📊 취합 Excel 파일 읽는 중...")
    success_list, incomplete_list = read_excel_data()

    print(f"✓ 접수 완료: {len(success_list)}명")
    print(f"✓ 서류 미비: {len(incomplete_list)}명")
    print()

    sender_email = config.EMAIL_ACCOUNT

    # 2. 접수 완료 메일 생성
    if success_list:
        print("=" * 60)
        print("✅ 접수 완료 명단")
        print("=" * 60)

        for idx, student in enumerate(success_list, 1):
            print(f"{idx}. {student['name']} ({student['email']}) - {student['category']}")

            # HTML 생성
            html_content = get_success_email_html(
                student['name'],
                student['category'],
                student['submission_time'],
                sender_email
            )

            # 파일로 저장
            filename = f"email_success_{idx}_{student['name']}.html"
            with open(filename, 'w', encoding='utf-8') as f:
                f.write(html_content)
            print(f"   → {filename} 생성 완료")

        print()

    # 3. 서류 미비 메일 생성
    if incomplete_list:
        print("=" * 60)
        print("⚠️  서류 미비 명단")
        print("=" * 60)

        for idx, student in enumerate(incomplete_list, 1):
            print(f"{idx}. {student['name']} ({student['email']}) - {student['category']}")
            print(f"   누락: {', '.join(student['missing_docs'])}")

            # HTML 생성
            html_content = get_incomplete_email_html(
                student['name'],
                student['category'],
                student['submission_time'],
                student['missing_docs'],
                sender_email
            )

            # 파일로 저장
            filename = f"email_incomplete_{idx}_{student['name']}.html"
            with open(filename, 'w', encoding='utf-8') as f:
                f.write(html_content)
            print(f"   → {filename} 생성 완료")

        print()

    # 4. 요약 정보 생성
    summary_html = f"""
<!DOCTYPE html>
<html lang="ko">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>이메일 발송 명단</title>
    <style>
        body {{
            font-family: 'Malgun Gothic', sans-serif;
            max-width: 1000px;
            margin: 40px auto;
            padding: 20px;
            background-color: #f5f5f5;
        }}
        .container {{
            background: white;
            padding: 30px;
            border-radius: 8px;
            box-shadow: 0 2px 4px rgba(0,0,0,0.1);
        }}
        h1 {{
            color: #2563eb;
            border-bottom: 3px solid #2563eb;
            padding-bottom: 10px;
        }}
        h2 {{
            color: #059669;
            margin-top: 30px;
        }}
        .stats {{
            display: flex;
            gap: 20px;
            margin: 20px 0;
        }}
        .stat-box {{
            flex: 1;
            padding: 20px;
            border-radius: 8px;
            text-align: center;
        }}
        .stat-box.success {{
            background: #d1fae5;
            border-left: 4px solid #10b981;
        }}
        .stat-box.incomplete {{
            background: #fee2e2;
            border-left: 4px solid #ef4444;
        }}
        .stat-number {{
            font-size: 36px;
            font-weight: bold;
            margin: 10px 0;
        }}
        .stat-label {{
            font-size: 16px;
            color: #6b7280;
        }}
        table {{
            width: 100%;
            border-collapse: collapse;
            margin: 20px 0;
        }}
        th, td {{
            padding: 12px;
            text-align: left;
            border-bottom: 1px solid #e5e7eb;
        }}
        th {{
            background-color: #f9fafb;
            font-weight: 600;
            color: #374151;
        }}
        .email {{
            color: #2563eb;
        }}
        .missing {{
            color: #dc2626;
            font-size: 14px;
        }}
        .file-link {{
            color: #059669;
            text-decoration: none;
            font-size: 14px;
        }}
        .file-link:hover {{
            text-decoration: underline;
        }}
    </style>
</head>
<body>
    <div class="container">
        <h1>📧 이메일 발송 명단</h1>
        <p>생성 시간: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}</p>

        <div class="stats">
            <div class="stat-box success">
                <div class="stat-label">접수 완료</div>
                <div class="stat-number">{len(success_list)}명</div>
            </div>
            <div class="stat-box incomplete">
                <div class="stat-label">서류 미비</div>
                <div class="stat-number">{len(incomplete_list)}명</div>
            </div>
        </div>

        <h2>✅ 접수 완료 명단</h2>
        <table>
            <tr>
                <th>번호</th>
                <th>이름</th>
                <th>이메일</th>
                <th>참여부문</th>
                <th>접수일시</th>
                <th>HTML 파일</th>
            </tr>
"""

    for idx, student in enumerate(success_list, 1):
        summary_html += f"""
            <tr>
                <td>{idx}</td>
                <td>{student['name']}</td>
                <td class="email">{student['email']}</td>
                <td>{student['category']}</td>
                <td>{student['submission_time']}</td>
                <td><a href="email_success_{idx}_{student['name']}.html" class="file-link">📄 열기</a></td>
            </tr>
"""

    summary_html += """
        </table>

        <h2>⚠️ 서류 미비 명단</h2>
        <table>
            <tr>
                <th>번호</th>
                <th>이름</th>
                <th>이메일</th>
                <th>참여부문</th>
                <th>누락 서류</th>
                <th>HTML 파일</th>
            </tr>
"""

    for idx, student in enumerate(incomplete_list, 1):
        missing_str = '<br>'.join(student['missing_docs'])
        summary_html += f"""
            <tr>
                <td>{idx}</td>
                <td>{student['name']}</td>
                <td class="email">{student['email']}</td>
                <td>{student['category']}</td>
                <td class="missing">{missing_str}</td>
                <td><a href="email_incomplete_{idx}_{student['name']}.html" class="file-link">📄 열기</a></td>
            </tr>
"""

    summary_html += """
        </table>

        <hr style="margin: 40px 0; border: none; border-top: 1px solid #e5e7eb;">

        <h2>📋 사용 방법</h2>
        <ol style="line-height: 2;">
            <li>위 표에서 <strong>📄 열기</strong> 링크를 클릭하여 HTML 파일을 엽니다.</li>
            <li>열린 HTML 페이지에서 <code>Ctrl + A</code> (전체 선택) → <code>Ctrl + C</code> (복사)</li>
            <li>Outlook에서 새 메일 작성 후 본문에 <code>Ctrl + V</code> (붙여넣기)</li>
            <li>받는 사람에 학생 이메일 주소를 입력</li>
            <li>제목 입력:
                <ul>
                    <li>접수 완료: <code>[현장실습 공모전] 신청서 접수 완료</code></li>
                    <li>서류 미비: <code>[현장실습 공모전] 신청서 서류 미비 안내</code></li>
                </ul>
            </li>
            <li>보내기!</li>
        </ol>
    </div>
</body>
</html>
"""

    # 요약 파일 저장
    with open("email_summary.html", 'w', encoding='utf-8') as f:
        f.write(summary_html)

    print("=" * 60)
    print("✅ 모든 템플릿 생성 완료!")
    print("=" * 60)
    print()
    print(f"📄 총 {len(success_list) + len(incomplete_list) + 1}개 HTML 파일 생성됨")
    print()
    print("🎯 다음 단계:")
    print("   1. email_summary.html을 브라우저로 열어서 명단 확인")
    print("   2. 각 학생별 HTML 파일을 열어서 Outlook에 복사/붙여넣기")
    print()


if __name__ == "__main__":
    generate_html_templates()
