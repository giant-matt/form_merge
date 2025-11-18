# 현장실습 공모전 신청서 자동 수집 시스템

Outlook 메일에서 공모전 신청서를 자동으로 수집하고, 첨부파일을 정리하며, 데이터를 취합하는 시스템입니다.

## 📋 주요 기능

1. **자동 메일 수집**: Outlook에서 특정 제목의 메일 자동 수집
2. **메일 자동 분류**: 수집 대상 메일을 '공모전/공모전 접수' 폴더로 자동 이동
3. **Excel 데이터 파싱**: 신청서 양식에서 데이터 자동 추출
4. **파일 자동 정리**: 첨부파일을 적절한 폴더로 분류 및 저장
5. **ZIP 파일 압축 해제**: 압축된 첨부파일 자동 해제
6. **데이터 취합**: 모든 신청서 정보를 하나의 Excel로 통합
7. **중복 제출 관리**: 재제출 시 버전 관리 (v2, v3...)
8. **알림 시스템**: 데스크톱 알림 및 Teams 알림
9. **자동 스케줄 실행**: 20분마다 자동으로 메일 수집 (Windows 작업 스케줄러)

## 🗂️ 프로젝트 구조

```
form_merge/
├── config.py              # 설정 파일
├── email_collector.py     # Outlook 메일 수집 모듈
├── excel_parser.py        # Excel 데이터 파싱 모듈
├── file_organizer.py      # 파일 정리 모듈
├── data_aggregator.py     # 데이터 취합 모듈
├── notification.py        # 알림 시스템 모듈
├── main.py                # 메인 실행 스크립트
├── requirements.txt       # 필요한 라이브러리
├── README.md              # 이 파일
└── templates/             # 신청서 템플릿
    └── 현장실습공모전 신청서 양식.xlsx
```

## 🚀 설치 및 설정

### 1. 필수 프로그램
- Python 3.8 이상
- Microsoft Outlook (설치 및 로그인 필수)

### 2. 라이브러리 설치

```bash
# 가상환경 활성화
venv\Scripts\activate

# 라이브러리 설치
pip install -r requirements.txt
```

### 3. 설정 파일 수정

[config.py](config.py) 파일을 열어 다음 항목을 수정하세요:

```python
# 메일 계정
EMAIL_ACCOUNT = "your_email@ulsan.ac.kr"

# Teams Webhook URL (선택사항)
TEAMS_WEBHOOK_URL = "https://outlook.office.com/webhook/xxxxx"
```

### 4. 저장 경로 확인

기본 저장 경로는 다음과 같이 설정되어 있습니다:
```
D:\USER\UOU\RISE 사업_지역혁신인재양성파트-03_현장실습지원센터 - 문서\05_장기현장실습\02_2025학년도 하반기\14_공모전\3. 신청서접수
```

필요 시 [config.py](config.py)의 `BASE_SAVE_PATH`를 수정하세요.

## 📧 메일 형식

학생들은 다음 형식으로 메일을 제출해야 합니다:

**제목 형식**:
```
[2025-하반기 현장실습 공모전 신청]_참가부문_학번_이름
```

**예시**:
```
[2025-하반기 현장실습 공모전 신청]_문제해결능력부문_20010203_김철수
```

**첨부파일**:
- 신청서 Excel 파일 (필수)
- 서약서 PDF
- 개인정보 동의서 PDF
- 작품 개요서 (한글 파일)
- 작품 파일 (PPT, 영상 등)
- ZIP 파일로 압축 가능

## 📁 자동 생성되는 폴더 구조

```
3. 신청서접수/
├── 신청서_취합목록.xlsx                    # 전체 신청서 취합 파일
├── Challenge_장기현장실습_20210001_홍길동/  # 신청서 폴더
│   ├── 신청서_공모전.xlsx
│   ├── 서약서.pdf
│   ├── 개인정보동의서.pdf
│   ├── 작품개요서.hwp
│   └── 작품_PPT.pptx
└── Challenge_장기현장실습_20210001_홍길동_v2/  # 재제출 (버전 관리)
    └── ...
```

**폴더명 형식**: `{참가부문}_{실습유형}_{학번}_{이름}`

## 🎮 실행 방법

### 방법 1: BAT 파일로 수동 실행

프로젝트 폴더에서 `메일수집_자동실행.bat` 파일을 더블클릭하세요.

### 방법 2: 자동 스케줄러 설정 (권장)

**간단한 방법:**
1. `setup_scheduler.bat` 파일을 **관리자 권한으로 실행**
2. 자동으로 20분마다 실행되도록 설정됩니다
3. 제거하려면 `remove_scheduler.bat` 실행

**메일 처리 흐름:**
1. 받은편지함에서 '공모전' 키워드가 포함된 메일 검색
2. 해당 메일을 **'공모전 접수/공모전 신청'** 폴더로 자동 이동 (처리 대기)
3. 첨부파일 다운로드 및 데이터 추출
4. 처리 성공 → **'공모전 접수/공모전 취합'** 폴더로 최종 이동
5. 처리 실패 → **'공모전 접수/공모전 오류'** 폴더로 이동 (오류 확인 필요)

**Outlook 폴더 구조 (uou_internship 계정):**
```
받은 편지함
└── 공모전 접수/
    ├── 공모전 신청/     ← 처리 대기 중인 메일
    ├── 공모전 취합/     ← 처리 완료된 메일
    └── 공모전 오류/     ← 오류 발생한 메일
```

### 방법 3: 수동으로 Windows 작업 스케줄러 설정

1. **작업 스케줄러 열기**
   - `Win + R` → `taskschd.msc` 입력

2. **새 작업 만들기**
   - 우측 "작업 만들기" 클릭

3. **일반 탭 설정**
   - 이름: `현장실습 공모전 신청서 자동수집`
   - 설명: `10분마다 Outlook 메일 확인 및 신청서 수집`
   - "사용자 로그온 여부에 관계없이 실행" 선택
   - "가장 높은 수준의 권한으로 실행" 체크

4. **트리거 탭 설정**
   - "새로 만들기" 클릭
   - 작업 시작: "일정 시작"
   - 고급 설정:
     - "다음 시간마다 반복": `10분`
     - "다음 기간 동안": `무기한`
   - "사용": 체크

5. **동작 탭 설정**
   - "새로 만들기" 클릭
   - 동작: "프로그램 시작"
   - 프로그램/스크립트:
     ```
     D:\USER\OneDrive - UOU\01_개인\Claude AI\projects_window\form_merge\venv\Scripts\python.exe
     ```
   - 인수 추가:
     ```
     main.py
     ```
   - 시작 위치:
     ```
     D:\USER\OneDrive - UOU\01_개인\Claude AI\projects_window\form_merge
     ```

6. **조건 탭 설정**
   - "컴퓨터의 전원이 AC 전원을 사용하는 경우에만 작업 시작" 체크 해제
   - "다음 네트워크 연결을 사용할 수 있는 경우에만 작업 시작" 선택: "모든 연결"

7. **설정 탭**
   - "작업 실행 실패 시 다시 시작 간격": `1분` (3번 시도)

8. **저장**
   - "확인" 클릭하여 작업 저장

## 📊 로그 확인

로그 파일 위치:
```
form_merge/logs/mail_collector.log
```

로그 레벨은 [config.py](config.py)에서 조정 가능:
- DEBUG: 상세한 디버그 정보
- INFO: 일반 정보 (기본값)
- WARNING: 경고
- ERROR: 오류
- CRITICAL: 치명적 오류

## 🔔 알림 설정

### 데스크톱 알림
- 기본적으로 활성화되어 있습니다
- [config.py](config.py)에서 `USE_DESKTOP_NOTIFICATION = False`로 비활성화 가능

### Teams 알림
1. Teams 채널에서 Webhook URL 발급
   - Teams → 채널 → 설정 → 커넥터 → "수신 웹후크" 추가
2. [config.py](config.py)에서 `TEAMS_WEBHOOK_URL` 설정
3. `USE_TEAMS_NOTIFICATION = True` 확인

## 🧪 테스트

각 모듈을 개별적으로 테스트할 수 있습니다:

```bash
# 설정 확인
python config.py

# Outlook 연결 테스트
python email_collector.py

# Excel 파싱 테스트
python excel_parser.py

# 파일 정리 테스트
python file_organizer.py

# 데이터 취합 테스트
python data_aggregator.py

# 알림 테스트
python notification.py
```

## ⚠️ 주의사항

1. **Outlook 실행 필수**
   - 프로그램 실행 시 Outlook이 실행 중이어야 합니다
   - 메일 계정에 로그인되어 있어야 합니다

2. **OneDrive 동기화**
   - 저장 경로가 OneDrive인 경우 동기화 상태를 확인하세요
   - 동기화 중일 때 파일 접근이 느려질 수 있습니다

3. **메일 제목 형식**
   - 학생들에게 정확한 제목 형식을 안내해야 합니다
   - 형식이 맞지 않으면 자동 처리되지 않습니다

4. **첨부파일**
   - Excel 신청서 파일이 반드시 첨부되어야 합니다
   - 지원되는 파일 형식: `.xlsx`, `.xls`, `.pdf`, `.hwp`, `.ppt`, `.pptx`, `.mp4`, `.zip` 등

5. **권한**
   - 저장 경로에 대한 읽기/쓰기 권한이 필요합니다

## 🐛 문제 해결

### Outlook 연결 실패
```
오류: Outlook 연결 실패
해결: Outlook이 실행 중인지, 메일 계정에 로그인되어 있는지 확인
```

### pywin32 오류
```
오류: ImportError: DLL load failed
해결:
1. 관리자 권한으로 CMD 실행
2. python -m pip install --upgrade pywin32
3. python venv\Scripts\pywin32_postinstall.py -install
```

### 경로 오류
```
오류: 폴더를 찾을 수 없습니다
해결: config.py의 BASE_SAVE_PATH 경로 확인
```

### Excel 파싱 오류
```
오류: Excel 파일 로드 실패
해결: 신청서 양식이 올바른지 확인 (templates/ 폴더의 양식과 동일해야 함)
```

## 📞 지원

문제가 발생하거나 기능 추가가 필요한 경우:
1. 로그 파일 확인 (`logs/mail_collector.log`)
2. 시스템 관리자에게 문의

## 📄 라이선스

내부 업무용 프로그램

## 🔄 버전 정보

- **v1.0.0** (2025-10-30): 초기 버전
  - Outlook 메일 자동 수집
  - Excel 데이터 파싱
  - 파일 자동 정리
  - 데이터 취합
  - 알림 시스템
  - 중복 제출 버전 관리
