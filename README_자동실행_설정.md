# ETF 비교 리포트 — 클라우드 자동 실행 설정 안내

이 폴더는 PC 없이 매일 ETF 구성종목 비교 HTML을 만들고, iPhone에서 링크로 볼 수 있게 하려는 배포용 묶음입니다.
**텔레그램용 PNG 이미지는 만들지 않습니다. HTML만 생성합니다.**

## 목표
1. GitHub Actions가 평일 아침(한국시간)에 `etf_compare_telegram_ready4.py`를 실행합니다.
2. 생성된 `data/mobile_site/index.html`을 GitHub Pages로 배포합니다.
3. iPhone Safari에서 Pages 주소를 열고 "홈 화면에 추가"합니다.

## 폴더 구성
| 경로 | 설명 |
|---|---|
| `etf_compare_telegram_ready4.py` | 본 스크립트. 수정 없이 리눅스(ubuntu-latest, Python 3.13)에서 동작하도록 되어 있음 |
| `requirements.txt` | 필요한 패키지 (PC에서 검증된 버전으로 고정) |
| `.github/workflows/daily.yml` | 자동 실행 + 데이터 커밋 + Pages 배포 워크플로 |
| `.gitignore` | 백업·로그·리포트(PNG 포함 100MB 이상) 제외 |
| `data/raw/` | 운용사에서 받은 원본 (다음 날 비교의 '전일' 자료로 쓰임) |
| `data/normalized/` | 정규화 CSV (3·5·10거래일 기간 비교에 필요) |
| `data/mobile_site/index.html` | 배포되는 페이지. 실행할 때마다 새로 생성됨 |

## 실행 명령
```
pip install -r requirements.txt
python etf_compare_telegram_ready4.py --no-telegram-images --no-open
```
- 처리에 성공한 ETF가 하나도 없으면 종료 코드 1로 끝납니다. 이 경우 워크플로는 배포하지 않습니다.
- 날짜 계산은 코드 안에서 한국시간(KST)으로 고정되어 있어 서버 시간대와 관계없습니다.

## 설정 순서 (다른 AI/작업자용)
1. 이 폴더를 루트로 하는 새 GitHub 저장소를 만들고 전체를 push합니다.
   - **무료 계정에서 GitHub Pages를 쓰려면 저장소가 공개(public)여야 합니다.** 비공개로 하려면 Pages 대신 Cloudflare Pages 등을 써야 하고, 워크플로의 `upload-pages-artifact` / `deploy` 부분을 바꿔야 합니다.
2. 저장소 Settings → Pages → Source를 **GitHub Actions**로 설정합니다.
   (CLI: `gh api repos/<owner>/<repo>/pages -X POST -f build_type=workflow`)
3. Actions 탭에서 "ETF 일간 리포트"를 **Run workflow**로 한 번 수동 실행합니다.
4. 성공하면 `https://<owner>.github.io/<repo>/`에서 페이지가 열립니다.

## 실행 일정
- `40 22 * * 0-4` (UTC) = 한국시간 **평일 07:40**
- `10 0 * * 1-5` (UTC) = 한국시간 **평일 09:10** (TIGER 자료가 늦게 올라오는 날 대비)
- GitHub 예약 실행은 10~30분 늦게 시작될 수 있습니다.

## 첫 실행에서 꼭 확인할 점
- **해외 서버 접속 차단 여부:** GitHub 서버는 해외에 있습니다. 로그에서 아래 사이트가 정상 응답하는지 확인합니다.
  - timeetf.co.kr (TIME 코스닥/코스피)
  - samsungactive.co.kr (KoAct)
  - investments.miraeasset.com (TIGER)
  - dsetf.com (DS)
  
  일부가 차단되면 그 ETF만 빠지고 나머지로 페이지가 만들어집니다. 모두 차단되면 PC에서 실행하고 HTML만 업로드하는 방식으로 바꿔야 합니다.
- **시총 대비 강도:** `kiwoom-flow-radar/data/radar.sqlite`가 없으면 경고만 남기고 이 항목을 계산하지 않습니다. 지금 PC 환경에서도 이 DB가 없어 원래 계산되지 않고 있었으므로 달라지는 점은 없습니다.

## 주의
- 워크플로는 실행할 때마다 `data/raw`, `data/normalized`, `index.html`을 저장소에 다시 커밋합니다. 그래야 다음 날 비교와 기간 비교가 이어집니다.
- PC에서도 계속 원래 폴더(`D:\etf\etfnew`)로 실행하는 것은 문제없지만, 두 곳의 데이터는 서로 따로 쌓입니다.
- 로컬 검증: 2026-12-02 PC(Windows, Python 3.13)에서 위 실행 명령으로 정상 종료(코드 0)와 `index.html` 생성을 확인했습니다. GitHub Actions에서 실제로 실행해 본 적은 아직 없습니다.
