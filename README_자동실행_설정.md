# ETF 비교 리포트 — 자동 실행 현황과 남은 작업

이 폴더는 ETF 구성종목 비교 HTML을 매일 만들어 iPhone에서 링크로 볼 수 있게 하려는 배포용 묶음입니다.
**텔레그램용 PNG 이미지는 만들지 않습니다. HTML만 생성합니다.**

## 현재 구성 (2026-12-05 변경: PC 실행 방식)
| 항목 | 내용 |
|---|---|
| 실행 | **이 PC**의 Windows 작업 스케줄러 "ETF 비교 리포트 (PC 실행 후 GitHub 업로드)" — 평일 07:40, 09:15 |
| 하는 일 | `run_and_push.cmd` → `git pull` → 스크립트 실행(5개 ETF 모두 처리) → `data/raw`·`normalized`·`index.html` 커밋·push |
| 배포 | push로 `data/mobile_site/index.html`이 바뀌면 `.github/workflows/daily.yml`이 GitHub Pages에 올림 (클라우드 예약 실행은 껐음) |
| 주소 | https://sonjidol4-source.github.io/etf-compare/ |
| 로그 | `run_log.txt` (저장소에는 안 올라감) |

- 이유: KoAct(samsungactive.co.kr)·TIGER(miraeasset.com)가 해외 서버(GitHub Actions)를 403으로 막음. 국내 IP인 PC에서 돌려야 5개 모두 갱신됨.
- **아침에 PC가 켜져 있어야 함.** 꺼져 있었다면 켠 뒤 가능한 한 빨리 실행됨(StartWhenAvailable). 급하면 `run_and_push.cmd`를 직접 더블클릭.
- 수동 배포만 다시 하고 싶으면 GitHub Actions에서 "ETF 리포트 배포"를 Run workflow.
- 푸시가 막히면 `run_log.txt` 끝부분 확인 (`[실패] git push` 등).

iPhone: Safari에서 위 주소를 열고 공유 → "홈 화면에 추가".
(파일 앱에서 HTML 파일을 직접 열면 미리보기(Quick Look) 화면이라 탭·버튼이 눌리지 않습니다. 반드시 링크로 여세요.)

## 텔레그램 텍스트 알림 (구현됨, 봇 토큰 설정 필요)
- 보내는 내용: ETF별 **비중 증가 TOP5**, **수량 증가·감소 종목**(현금 제외) + 페이지 링크. 이미지 없음. **신규 편입, 비중 증가율 ≥20%, 수량 증가율 ≥10%**는 굵게+밑줄(기준은 스크립트의 `WEIGHT_RATE_HI`·`QTY_RATE_HI`).
- 아침 실행 때 `run_and_push.cmd`가 스크립트를 돌리면서 같이 보냄. 같은 (ETF, 기준일)은 한 번만 보냄(`data/logs/alert_sent.json`) → 09:15 재실행 때는 새로 갱신된 ETF만 감.
- 봇은 수급 레이더·피어앤펄스가 쓰는 것을 그대로 씀: `kiwoom-flow-radardataentry-telegram.dpapi`(개인 알림)를 Windows 계정으로 직접 해독해 읽음. 토큰 복사 없음. 수급레이더 채널로 보내려면 환경변수 `ETF_TG_DPAPI_FILE=board-telegram.dpapi`. 별도 봇을 쓰려면 `telegram_setup.py`(`~.etf_telegram.env`)가 우선 적용됨.
- 별도 설정 필요 없음 (위 봇 사용).
- 확인용: `python etf_compare_telegram_ready4.py --no-telegram-images --no-open --alert-dry-run` (전송 없이 문구만 출력), 끄기: `--no-alert`.

## 폴더 구성
| 경로 | 설명 |
|---|---|
| `etf_compare_telegram_ready4.py` | 본 스크립트. 수정 없이 리눅스(ubuntu-latest, Python 3.13)에서 동작 확인 |
| `run_and_push.cmd` | 작업 스케줄러가 실행: pull → 스크립트 → push |
| `telegram_setup.py` | 알림용 봇 토큰·chat id 1회 설정 |
| `requirements.txt` | 필요한 패키지 (PC에서 검증된 버전으로 고정) |
| `.github/workflows/daily.yml` | push 시 GitHub Pages 배포 (데이터 생성은 PC) |
| `.gitignore` / `.gitattributes` | 백업·로그·리포트 제외 / 줄바꿈 변환 금지(원본 엑셀 보호) |
| `data/raw/` | 운용사 원본 (다음 날 비교의 '전일' 자료) |
| `data/normalized/` | 정규화 CSV (3·5·10거래일 기간 비교에 필요) |
| `data/mobile_site/index.html` | 배포되는 페이지 |

## 워크플로 동작 메모
- 예약: `40 22 * * 0-4`, `10 0 * * 1-5` (UTC) = 한국시간 평일 07:40, 09:10. 10~30분 늦게 시작될 수 있음.
- 수동 실행 시 `force_refresh` 체크박스로 캐시 무시 재다운로드 가능.
  - **주의:** TIGER는 재다운로드 전에 기존 파일을 지우는 코드(`download_file`)라서, 403이 나면 원본이 사라집니다. 이를 막기 위해 워크플로는 `git add --ignore-removal`로 **삭제는 커밋하지 않도록** 해 두었습니다. 그래도 클라우드에서 `force_refresh`는 쓰지 않는 것이 좋습니다.
- 실행마다 `data/raw`, `data/normalized`, `index.html`을 `github-actions[bot]`이 커밋합니다. 로컬에서 작업하기 전에 `git pull` 하세요.
- 처리 성공한 ETF가 0개면 종료 코드 1 → 배포 안 함.
- 시총 대비 강도: `kiwoom-flow-radar/data/radar.sqlite`가 없으면 미산출 (PC에도 현재 없음).
- 인증: 실행마다 GitHub가 만드는 일회용 `GITHUB_TOKEN`만 사용. 개인 토큰·API 키 없음. 공개 저장소라 Actions·Pages 무료.
- Actions 로그에 Node.js 20 지원 종료 경고가 나오지만 현재 동작에는 문제 없음 (나중에 actions 버전 올리면 사라짐).
