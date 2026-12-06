@echo off
rem ETF 비교 리포트: PC(국내 IP)에서 실행 -> GitHub push -> Pages 자동 배포
rem 작업 스케줄러가 평일 아침에 이 파일을 실행한다. 로그: run_log.txt
setlocal
cd /d "%~dp0"
set "PY313=%LOCALAPPDATA%\Programs\Python\Python313\python.exe"
set "LOG=%~dp0run_log.txt"
rem 로그가 2MB를 넘으면 비우고 새로 시작 (5분마다 돌기 때문)
for %%A in ("%LOG%") do if %%~zA gtr 2000000 del "%LOG%"
set PYTHONUTF8=1
set PYTHONIOENCODING=utf-8

echo ===== %date% %time% 시작 =====>> "%LOG%"

git pull --ff-only >> "%LOG%" 2>&1
if errorlevel 1 (
  echo [실패] git pull>> "%LOG%"
  exit /b 1
)

"%PY313%" etf_compare_telegram_ready4.py --no-telegram-images --no-open >> "%LOG%" 2>&1
if errorlevel 1 (
  echo [실패] 스크립트 종료 코드 %errorlevel%>> "%LOG%"
  exit /b 2
)

rem 삭제는 커밋하지 않는다(다운로드 실패로 원본이 지워진 경우 보호)
git add --ignore-removal data/raw data/normalized data/mobile_site/index.html >> "%LOG%" 2>&1
git diff --cached --quiet
if %errorlevel%==0 (
  echo 변경 없음>> "%LOG%"
  exit /b 0
)
git commit -m "데이터 갱신 (PC) %date% %time:~0,5%" >> "%LOG%" 2>&1
git push >> "%LOG%" 2>&1
if errorlevel 1 (
  echo [실패] git push>> "%LOG%"
  exit /b 3
)
echo 완료>> "%LOG%"
exit /b 0
