# fsiradar

금융그룹·계열사 입찰공고를 모아 HTML·CSV 리포트로 만들고, 필요하면 Gmail로 보내는 수집기입니다.

## 대상

10개 그룹 43개 기관: KB, 신한, 하나, 우리, NH농협, IBK, JB, BNK, iM, KDB.
기관 목록과 URL은 `fsi_bid_collector.py`의 `LEGACY`(전용 수집기 6개)와 `SOURCES`(범용 수집 37개 + IBK 대체 소스 2개)에 있습니다.

## 실행

```
pip install -r requirements.txt
python fsi_bid_collector.py --days 7
```

결과물:

- `fsi_report.html`, `fsi_report.csv`: 수집 결과
- `fsi_status.csv`: 기관별 수집 상태(읽은 행 수, 실패 사유, 목록 URL)
- `fsi_debug/`: 목록을 못 읽은 기관의 화면(PNG)과 HTML

## Windows 원클릭 설치·매일 자동 발송

1. Python 3.10 이상과 Chrome을 설치합니다(Python 설치 시 "Add python.exe to PATH" 체크).
2. `setup_windows.bat`을 더블클릭합니다. 가상환경 생성과 패키지 설치 후, 보내는 Gmail 주소·받는 주소·앱 비밀번호·발송 시각(기본 07:00)을 묻습니다.
3. 설정이 끝나면 작업 스케줄러에 "FSIRadar Daily"가 등록되어 매일 그 시각에 수집 후 메일을 보냅니다.

- Gmail 앱 비밀번호: Google 계정에서 2단계 인증을 켠 뒤 https://myaccount.google.com/apppasswords 에서 16자리를 발급받습니다.
- 비밀번호와 나라장터 인증키는 Windows 자격 증명 관리자에 저장되고, 파일에는 남지 않습니다. 나머지 설정은 `fsi_config.json`에 저장됩니다.
- `run_now.bat`: 메일 없이 지금 한 번 수집하고 리포트를 엽니다.
- `run_daily.bat`: 예약 작업이 실행하는 파일입니다. 실행 로그는 `logs\날짜.log`에 30일간 남습니다.
- 예약 실행은 PC가 켜져 있고 해당 계정으로 로그인된 상태에서만 동작합니다.
- 설정 변경은 `setup_windows.bat`을 다시 실행하면 됩니다. 예약 해제: `schtasks /Delete /TN "FSIRadar Daily" /F`

## 주요 옵션

| 옵션 | 설명 |
|---|---|
| `--engine selenium\|auto\|static` | 기본은 selenium(Chrome으로 렌더링 후 수집). auto는 requests 우선, static은 requests만 |
| `--only KB,하나` | 그룹/기관명 부분일치로 일부만 수집 |
| `--headed` | Chrome 창을 띄워 실행(헤드리스 차단 사이트용) |
| `--hide-empty` | 공고 0건 기관을 리포트에서 제외 |
| `--selenium-workers 4` | 동시에 띄울 Chrome 수 |
| `--insecure` | TLS 인증서 검증 생략 |
| `--send-email --sender --receiver` | Gmail 발송. 앱 비밀번호는 환경변수 `FSI_SMTP_PASSWORD` 권장 |

환경변수 `CHROMEDRIVER`(드라이버 경로), `CHROME_BINARY`(Chrome 경로)로 브라우저를 직접 지정할 수 있습니다.

## 나라장터 연동 (선택)

IBK기업은행·KDB산업은행처럼 나라장터에 공고를 올리는 기관은 조달청 입찰공고정보서비스 API로 받습니다.
공공데이터포털에서 "조달청_나라장터 입찰공고정보서비스" 활용신청 후 받은 인증키(Decoding)를 넣으면 됩니다.

```
set G2B_SERVICE_KEY=발급받은키        (Linux/macOS: export G2B_SERVICE_KEY=...)
python fsi_bid_collector.py --days 7
```

- 기본 대상: 수요기관 "중소기업은행", "한국산업은행" (용역·물품·공사·외자·기타)
- 기관 추가: `--g2b-orgs 한국수출입은행,신용보증기금`
- 인증키가 없으면 나라장터 수집만 건너뜁니다.

## 관심 키워드·신규 표시 (선택)

| 옵션 | 설명 |
|---|---|
| `--keywords 가상화,서버,클라우드,보안` | 제목에 키워드가 하나라도 있는 공고만 리포트에 남김 |
| `--state fsi_seen.json` | 이전 실행 기록을 저장해, 처음 보는 공고만 NEW로 표시(첫 실행은 기존처럼 오늘·어제 기준) |

## 알려진 한계

- 나라장터 API의 주소·오퍼레이션명·파라미터·응답 필드는 조달청 OpenAPI 참고자료 v1.3(2026.11.10)에 맞췄습니다. 실제 인증키로 호출해 본 것은 아닙니다.
- 범용 수집 소스는 실제 사이트 대상 전체 실행 검증이 끝나지 않았습니다. 첫 실행 후 `fsi_status.csv`로 실패 기관을 확인하세요.
- 신한DS, BNK시스템, 신한투자증권 전자구매, 하나손해보험은 해외 IP 접속을 막는 것으로 보여 국내에서 실행해야 합니다.
- 일반 공지 게시판은 입찰·제안요청·RFP 등 키워드가 있는 글만 남기므로, 키워드 없는 입찰성 공고는 빠질 수 있습니다.
- 공개 입찰 게시판을 찾지 못한 계열사(KB캐피탈·라이프, 전북은행, JB우리캐피탈, iM뱅크 등)는 포함되지 않았습니다.
