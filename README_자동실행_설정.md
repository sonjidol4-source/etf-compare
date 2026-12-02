# ETF 비교 리포트 — 자동 실행 현황과 남은 작업

이 폴더는 ETF 구성종목 비교 HTML을 매일 만들어 iPhone에서 링크로 볼 수 있게 하려는 배포용 묶음입니다.
**텔레그램용 PNG 이미지는 만들지 않습니다. HTML만 생성합니다.**

## 현재 상태 (2026-12-02 기준)
| 항목 | 상태 |
|---|---|
| GitHub 저장소 | https://github.com/sonjidol4-source/etf-compare (공개, 이 폴더가 루트, 브랜치 `main`) |
| GitHub Pages | **https://sonjidol4-source.github.io/etf-compare/** — Source: GitHub Actions로 설정 완료 |
| 워크플로 | `.github/workflows/daily.yml` — 평일 한국시간 07:40, 09:10 예약 실행 + 수동 실행 |
| 수동 실행 결과 | 성공. 현재 페이지에 ETF 5개 모두 표시 (12/1 → 12/2, PC에서 받아 둔 캐시 사용) |

iPhone: Safari에서 위 Pages 주소를 열고 공유 → "홈 화면에 추가".
(파일 앱에서 HTML 파일을 직접 열면 미리보기(Quick Look) 화면이라 탭·버튼이 눌리지 않습니다. 반드시 링크로 여세요.)

## ⚠️ 확인된 문제: 해외 서버에서 2개 운용사 차단
GitHub Actions(해외 데이터센터)에서 캐시 없이 새로 받아 본 결과:

| ETF | 사이트 | 결과 |
|---|---|---|
| TIME 코스닥 / TIME 코스피 | timeetf.co.kr | 정상 |
| DS 코스닥 | dsetf.com | 정상 |
| KoAct 코스닥 | samsungactive.co.kr | **403 Forbidden** |
| TIGER 코스닥 | investments.miraeasset.com | **403 Forbidden** |

→ 지금 구성 그대로 두면 **다음 영업일부터 클라우드에서는 3개만 갱신**되고, KoAct·TIGER는 페이지에서 "자료 없음"으로 빠집니다.

### 해결 선택지 (아직 결정 안 됨)
1. **PC에서 실행 + 업로드 (추천):** 원래 PC 폴더(`D:\etf\etfnew`, 국내 IP)에서 스크립트를 실행한 뒤 `index.html`과 `data/raw`, `data/normalized`를 이 저장소에 push. 5개 모두 처리됨. 아침에 PC가 켜져 있어야 하며 Windows 작업 스케줄러로 자동화 가능.
   - 이때 GitHub 쪽 예약 실행(`schedule`)은 끄거나, PC 업로드와 충돌하지 않게 정리해야 합니다. Pages 배포는 push 시 실행되도록 바꾸면 됩니다.
2. **클라우드에서 3개만:** 지금 그대로. PC 불필요, KoAct·TIGER 제외.
3. **국내 IP 경유:** 국내 클라우드 서버(유료)나 self-hosted runner를 국내 PC에 두는 방식. 설정이 복잡함.

PC 쪽 실행 명령 (Python 3.13):
```
python etf_compare_telegram_ready4.py --no-telegram-images --no-open
```

## 남은 작업: 텍스트 알림 (요청됨, 미구현)
사용자 요청: **"수량 변화"와 "비중 증가"만 텍스트로 알려 주기.**
- 추천 방식: 텔레그램 봇 메시지. 봇은 사용자가 BotFather에서 직접 만들고, 봇 토큰과 chat id는 사용자가 직접 넣어야 합니다 (GitHub Secrets 또는 PC 환경변수). 토큰을 코드나 저장소에 넣지 마세요.
- 참고할 코드: 스크립트 안의 `_build_view_data()` 결과(`up`/`dn` = 비중 증가/감소, `qUp`/`qDn` = 수량 증가/감소), `_qty_names_text()`(수량 변화 종목 이름 텍스트), `write_combined_report()`(ETF 통합 txt 리포트).
- 알림은 실제로 5개를 모두 처리할 수 있는 곳(위 선택지 1이면 PC)에서 보내는 것이 맞습니다.

## 폴더 구성
| 경로 | 설명 |
|---|---|
| `etf_compare_telegram_ready4.py` | 본 스크립트. 수정 없이 리눅스(ubuntu-latest, Python 3.13)에서 동작 확인 |
| `requirements.txt` | 필요한 패키지 (PC에서 검증된 버전으로 고정) |
| `.github/workflows/daily.yml` | 자동 실행 + 데이터 커밋 + Pages 배포 |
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
