# 빠른 시작 가이드

## 1단계: 필수 설정 (5분)

### A. config.py 수정

[config.py](config.py) 파일을 열어 다음 2가지만 수정하세요:

```python
# 1. 메일 계정 설정 (실제 Outlook 메일 주소로 변경)
EMAIL_ACCOUNT = "your_email@ulsan.ac.kr"

# 2. Teams 알림 (선택사항 - 사용하려면 Webhook URL 입력)
TEAMS_WEBHOOK_URL = ""  # 비워두면 Teams 알림 비활성화
```

**중요**: 다른 설정은 그대로 두셔도 됩니다!

---

## 2단계: 첫 실행 테스트 (2분)

### 터미널에서 실행:

```bash
# 1. 가상환경 활성화
venv\Scripts\activate

# 2. 프로그램 실행
python main.py
```

### 예상 결과:

```
======================================================================
현장실습 공모전 신청서 자동 수집 시스템 시작
실행 시간: 2025-10-30 16:00:00
======================================================================

[1단계] 메일 수집 중...
처리할 메일이 없습니다.

시스템 종료
```

✅ **이 메시지가 보이면 성공입니다!**

---

## 3단계: Windows 작업 스케줄러 설정 (5분)

### 방법 1: 배치 파일 사용 (추천)

1. 아래 내용을 `run_collector.bat` 파일로 저장:

```batch
@echo off
cd /d "D:\USER\OneDrive - UOU\01_개인\Claude AI\projects_window\form_merge"
call venv\Scripts\activate
python main.py
pause
```

2. `run_collector.bat` 파일을 더블클릭해서 실행 테스트

3. **작업 스케줄러 설정**:
   - `Win + R` → `taskschd.msc`
   - 우측 "기본 작업 만들기" 클릭
   - 이름: `공모전신청서수집`
   - 트리거: "매일" → 고급 설정에서 "10분마다 반복"
   - 동작: `run_collector.bat` 파일 선택

### 방법 2: 직접 Python 실행

작업 스케줄러에서:
- 프로그램: `D:\USER\OneDrive - UOU\01_개인\Claude AI\projects_window\form_merge\venv\Scripts\python.exe`
- 인수: `main.py`
- 시작 위치: `D:\USER\OneDrive - UOU\01_개인\Claude AI\projects_window\form_merge`

---

## 4단계: 테스트 메일 보내기

### 테스트 메일 형식:

**제목**:
```
[2025-하반기 현장실습 공모전 신청]_문제해결능력부문_20210001_홍길동
```

**첨부파일**:
- 신청서 Excel 파일 (작성된 양식)

### 확인사항:

1. 메일 발송 후 10분 이내에 처리됨
2. 저장 경로에 폴더 생성 확인:
   ```
   Challenge_장기현장실습_20210001_홍길동/
   ```
3. 취합 Excel 파일 생성 확인:
   ```
   신청서_취합목록.xlsx
   ```

---

## 자주 묻는 질문 (FAQ)

### Q1. Outlook이 설치되어 있지 않은데?
**A**: Outlook 데스크톱 앱이 반드시 필요합니다. 웹 버전(OWA)으로는 작동하지 않습니다.

### Q2. 메일이 수집되지 않아요
**A**: 체크리스트:
- ✅ Outlook이 실행 중인가?
- ✅ 메일 계정에 로그인되어 있는가?
- ✅ 메일 제목 형식이 맞는가?
- ✅ 첨부파일이 있는가?

### Q3. 경로를 변경하고 싶어요
**A**: [config.py](config.py)의 `BASE_SAVE_PATH`를 수정하세요.

### Q4. Teams 알림이 오지 않아요
**A**: Teams Webhook URL이 올바르게 설정되었는지 확인하세요. 비워두면 Teams 알림이 비활성화됩니다.

### Q5. 로그는 어디서 볼 수 있나요?
**A**: `logs/mail_collector.log` 파일을 확인하세요.

### Q6. 같은 학생이 재제출하면?
**A**: 자동으로 버전 관리됩니다:
- 첫 제출: `Challenge_장기현장실습_20210001_홍길동`
- 재제출: `Challenge_장기현장실습_20210001_홍길동_v2`
- 3번째: `Challenge_장기현장실습_20210001_홍길동_v3`

---

## 도움이 필요하신가요?

### 1. 로그 확인
```bash
# 로그 파일 열기
notepad logs\mail_collector.log
```

### 2. 개별 모듈 테스트
```bash
# Outlook 연결 테스트
python email_collector.py

# Excel 파싱 테스트
python excel_parser.py

# 알림 테스트
python notification.py
```

### 3. 전체 설정 확인
```bash
python config.py
```

---

## 체크리스트

초기 설정 완료를 확인하세요:

- [ ] Python 가상환경 생성 및 라이브러리 설치
- [ ] config.py에서 EMAIL_ACCOUNT 설정
- [ ] 수동 실행 테스트 (python main.py)
- [ ] 저장 경로 확인 (폴더가 자동 생성되는지)
- [ ] Windows 작업 스케줄러 등록
- [ ] 테스트 메일 발송 및 처리 확인
- [ ] 취합 Excel 파일 생성 확인
- [ ] 데스크톱 알림 작동 확인
- [ ] (선택) Teams 알림 작동 확인

모두 체크되셨다면 설정 완료입니다! 🎉

---

## 빠른 명령어 모음

```bash
# 가상환경 활성화
venv\Scripts\activate

# 프로그램 실행
python main.py

# 로그 보기
type logs\mail_collector.log

# 설정 확인
python config.py

# 각 모듈 테스트
python email_collector.py
python excel_parser.py
python notification.py
```

---

더 자세한 내용은 [README.md](README.md)를 참고하세요.
