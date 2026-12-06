"""
ETF 일간 변화 비교 + HTML 리포트 자동 생성 (통합본)
═══════════════════════════════════════════════════════════════════════
매일 ETF 구성종목 다운로드 → 전일 대비 비교 → txt/csv 리포트 + HTML 리포트 생성

사용법:
    python etf_compare.py                    # 오늘 vs 전영업일
    python etf_compare.py --force-refresh    # 캐시 무시 재다운로드
    python etf_compare.py --date 2026-05-22  # 특정일 기준
    python etf_compare.py --no-html          # HTML 생성 생략
    python etf_compare.py --no-open          # 보고서 자동 열기 생략

출력:
    data/raw/         원본 엑셀
    data/normalized/  정규화 CSV
    data/reports/     txt/csv 리포트 + etf_MMDD_MMDD.html
    data/mobile_site/ 휴대폰 공개 링크용 index.html
═══════════════════════════════════════════════════════════════════════
"""
from datetime import date, datetime, timedelta, timezone
from html import escape
from pathlib import Path
from typing import Optional, Tuple
import argparse
import json
import logging
import os
import re
import shutil
import subprocess
import sys


def _relaunch_with_python313_if_needed() -> None:
    """Windows에서 .py 더블클릭이 Python 3.14로 연결돼도 3.13으로 자동 재실행한다.

    현재 PC의 Python 3.14 환경에서는 pandas 확장 DLL이 Windows 앱 제어 정책에
    차단될 수 있으므로, pandas를 import하기 전에 검증된 Python 3.13으로 넘긴다.
    """
    if os.name != "nt" or sys.version_info[:2] < (3, 14):
        return
    if os.environ.get("ETF_TRACKER_PY313_RELAUNCHED") == "1":
        return

    candidates = []
    local_appdata = os.environ.get("LOCALAPPDATA")
    if local_appdata:
        candidates.append(
            Path(local_appdata) / "Programs" / "Python" / "Python313" / "python.exe"
        )

    py_launcher = shutil.which("py")
    env = os.environ.copy()
    env["ETF_TRACKER_PY313_RELAUNCHED"] = "1"
    script = str(Path(__file__).resolve())

    # 설치 경로가 확인되면 그 실행파일을 직접 사용한다.
    for python_exe in candidates:
        if not python_exe.exists():
            continue
        try:
            completed = subprocess.run(
                [str(python_exe), script, *sys.argv[1:]],
                env=env,
                check=False,
            )
            raise SystemExit(completed.returncode)
        except OSError:
            continue

    # 설치 경로가 달라졌을 때는 Windows Python Launcher를 사용한다.
    if py_launcher:
        try:
            completed = subprocess.run(
                [py_launcher, "-3.13", script, *sys.argv[1:]],
                env=env,
                check=False,
            )
            raise SystemExit(completed.returncode)
        except OSError:
            pass

    print(
        "[오류] Python 3.14 대신 Python 3.13으로 실행해야 합니다.\n"
        "명령: py -3.13 \"" + script + "\"",
        file=sys.stderr,
    )
    raise SystemExit(1)


_relaunch_with_python313_if_needed()

import pandas as pd
import requests

# 한국 공휴일 (선택 의존성)
try:
    import holidays
    KR_HOLIDAYS = holidays.KR()
except ImportError:
    KR_HOLIDAYS = None

# ── 설정 ──────────────────────────────────────────────────────────────────────

KST = timezone(timedelta(hours=9))

BASE = Path(__file__).resolve().parent
DATA = BASE / "data"
RAW = DATA / "raw"
NORM = DATA / "normalized"
REPORTS = DATA / "reports"
LOGS = DATA / "logs"
MOBILE_SITE = DATA / "mobile_site"
# 종목 시가총액·종가를 읽는 kiwoom-flow-radar 저장 DB (읽기 전용). 없으면 시총 대비 강도는 미산출.
RADAR_DB = BASE / "kiwoom-flow-radar" / "data" / "radar.sqlite"

for p in [RAW, NORM, REPORTS, LOGS, MOBILE_SITE]:
    p.mkdir(parents=True, exist_ok=True)

TIMEOUT = 30
MIN_VALID_SIZE = 1000
USER_AGENT = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
    "AppleWebKit/537.36 (KHTML, like Gecko) "
    "Chrome/124.0.0.0 Safari/537.36"
)

EXCEL_XLSX_MAGIC = b"PK\x03\x04"
EXCEL_XLS_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"

SESSION = requests.Session()
SESSION.headers.update({"User-Agent": USER_AGENT})

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[
        logging.FileHandler(
            LOGS / f"etf_compare_{datetime.now(KST).date().isoformat()}.log",
            encoding="utf-8",
        ),
        logging.StreamHandler(),
    ],
)
log = logging.getLogger(__name__)

ETFS = {
    "timefolio_kosdaq": {
        "name": "TIME 코스닥액티브",
        "url": "https://timeetf.co.kr/pdf_excel.php?idx=24&cate=&pdfDate={date_dash}&",
        "ext": "xlsx",
        "parser": "timefolio",
        "html_id": "kq",
        "html_label": "타임폴리오 코스닥",
        "short_label": "TIME 코스닥",
    },
    "timefolio_kospi": {
        "name": "TIME 코스피액티브",
        "url": "https://timeetf.co.kr/pdf_excel.php?idx=11&cate=&pdfDate={date_dash}&",
        "ext": "xlsx",
        "parser": "timefolio",
        "html_id": "kp",
        "html_label": "타임폴리오 코스피",
        "short_label": "TIME 코스피",
    },
    "koact_kosdaq": {
        "name": "KoAct 코스닥액티브",
        "url": "https://www.samsungactive.co.kr/excel_pdf.do?fId=2ETFU6&gijunYMD={date_nodash}",
        "ext": "xls",
        "parser": "koact",
        "html_id": "ka",
        "html_label": "KoAct 코스닥액티브",
        "short_label": "KoAct 코스닥",
    },
    "tiger_kosdaq_active": {
        "name": "TIGER 코스닥액티브",
        "url": "https://investments.miraeasset.com/tigeretf/ko/product/search/detail/pdf/excel.do",
        "page_url": "https://investments.miraeasset.com/tigeretf/ko/product/search/detail/index.do?ksdFund=KR70204S0006",
        "ksd_fund": "KR70204S0006",
        "ext": "xls",
        "parser": "tiger",
        "html_id": "tg",
        "html_label": "TIGER 코스닥액티브",
        "short_label": "TIGER 코스닥",
    },
    "funetf_ds_kosdaq": {
        "name": "DS 코스닥액티브",
        # FunETF와 동일한 PDF 원자료를 제공하는 운용사 공식 페이지.
        # FunETF 공개 API의 429 제한을 피하고 최신/직전 영업일을 한 번에 받는다.
        "url": "https://dsetf.com/etf/0220B0",
        "page_url": "https://dsetf.com/etf/0220B0",
        "ext": "json",
        "parser": "funetf",
        "html_id": "ds",
        "html_label": "DS 코스닥액티브",
        "short_label": "DS 코스닥",
    },
}

# ── 날짜 유틸 ─────────────────────────────────────────────────────────────────

def _is_weekday_non_holiday(d: date) -> bool:
    if d.weekday() >= 5:
        return False
    if KR_HOLIDAYS is not None and d in KR_HOLIDAYS:
        return False
    return True


def is_business_day(d: date) -> bool:
    """한국거래소 개장일 여부. 공휴일 외에 근로자의날(5/1)과 연말 휴장일도 뺀다."""
    if not _is_weekday_non_holiday(d):
        return False
    if (d.month, d.day) == (5, 1):
        return False
    # 연말 휴장일: 그해 마지막 평일(공휴일 제외) 하루
    year_end = date(d.year, 12, 31)
    while not _is_weekday_non_holiday(year_end):
        year_end -= timedelta(days=1)
    return d != year_end


def next_business_day(d: date) -> date:
    result = d
    for _ in range(60):
        result += timedelta(days=1)
        if is_business_day(result):
            return result
    raise RuntimeError(f"60일 내 영업일을 찾지 못함: 기준일 {d}")


def last_business_day(d: date, n: int = 1) -> date:
    result = d
    count = 0
    safety = 0
    while count < n:
        result -= timedelta(days=1)
        safety += 1
        if safety > 60:
            raise RuntimeError(f"60일 내 영업일을 찾지 못함: 기준일 {d}")
        if is_business_day(result):
            count += 1
    return result

def target_dates(base: Optional[date] = None) -> Tuple[date, date]:
    # 실행 PC·서버의 시간대가 UTC여도 한국 날짜를 기준으로 계산한다.
    today = base or datetime.now(KST).date()
    if not is_business_day(today):
        curr = last_business_day(today + timedelta(days=1), 1)
    else:
        curr = today
    prev = last_business_day(curr, 1)
    return prev, curr

def auto_select_dates(base: Optional[date] = None, max_retries: int = 5,
                      force_refresh: bool = False) -> Tuple[date, date]:
    """한국 기준 실행일을 고정하고, 데이터 상태 때문에 전날로 후퇴하지 않는다."""
    prev, curr = target_dates(base)
    log.info(f"  [날짜 고정] 한국 기준 실행일: {prev} → {curr}")
    return prev, curr
def _raw_path(key: str, d: date) -> Path:
    return RAW / f"{key}_{d.isoformat()}.{ETFS[key]['ext']}"


def find_etf_dates(key: str, global_curr: date,
                   force_refresh: bool = False):
    """요청 기준일에 맞는 ETF별 비교 날짜를 확정한다.

    모든 ETF의 날짜는 'PDF 적용일'(전 영업일 종가 기준 구성) 하나로 통일한다.
    오래된 캐시를 임의로 최신 데이터처럼 사용하지 않는다.
    TIGER는 당일 자료가 아직 안 올라왔으면 하루 전 비교로 내려간다.
    """
    global_prev = last_business_day(global_curr, 1)

    if ETFS[key]["parser"] == "funetf":
        page_prev, page_curr = download_ds_official_snapshot(
            key, force_refresh=force_refresh
        )
        # 요청 기준일 자료가 로컬에 있으면 다른 ETF와 같은 날짜로 비교한다.
        if has_real_data(_raw_path(key, global_curr)) and has_real_data(_raw_path(key, global_prev)):
            log.info(f"  [{key}] 적용일: {global_prev} → {global_curr}")
            return global_prev, global_curr
        if page_prev is None or page_curr is None:
            return None, None
        if page_curr > global_curr:
            log.warning(
                f"  [{key}] 공식 페이지 최신 적용일({page_curr})이 기준일({global_curr})보다 "
                "뒤이고 기준일 자료가 로컬에 없음 — 건너뜀"
            )
            return None, None
        log.info(f"  [{key}] 적용일(공식 페이지 최신): {page_prev} → {page_curr}")
        return page_prev, page_curr

    candidates = [global_curr]
    if ETFS[key]["parser"] == "tiger":
        candidates.append(global_prev)  # 당일 미업로드 시 하루 전 비교

    for curr_d in candidates:
        prev_d = last_business_day(curr_d, 1)
        log.info(f"  [{key}] 목표 날짜: {prev_d} → {curr_d}")
        ok = True
        for label, d in (("전일", prev_d), ("당일", curr_d)):
            f, _ = download_file(key, d, force_refresh=force_refresh)
            if f is None or not has_real_data(f):
                log.warning(
                    f"  [{key}] {label}({d}) 유효 데이터 없음 "
                    "— 오래된 캐시로 대체하지 않음"
                )
                ok = False
                break
        if ok:
            return prev_d, curr_d

    return None, None
# ── 다운로드 ──────────────────────────────────────────────────────────────────

def is_valid_excel_bytes(content: bytes) -> bool:
    if len(content) < MIN_VALID_SIZE:
        return False
    return content[:4] == EXCEL_XLSX_MAGIC or content[:8] == EXCEL_XLS_MAGIC

def is_valid_excel_file(path: Path) -> bool:
    if not path.exists() or path.stat().st_size < MIN_VALID_SIZE:
        return False
    with open(path, "rb") as f:
        head = f.read(8)
    return head[:4] == EXCEL_XLSX_MAGIC or head[:8] == EXCEL_XLS_MAGIC

def _looks_like_tiger_data_row(row) -> bool:
    """Return True for an actual TIGER holding row, not title/header rows."""
    vals = ["" if pd.isna(v) else str(v).strip() for v in row]
    if len(vals) < 6:
        return False

    no, code, name, qty, amount, weight = vals[:6]
    if not re.fullmatch(r"\d+", no):
        return False
    if not re.fullmatch(r"\d{6}", code):
        return False
    if name in ("", "nan", "None", "종목명"):
        return False

    weight_num = re.sub(r"[,%\s]", "", weight)
    try:
        return float(weight_num) > 0
    except ValueError:
        return False

def _html_as_xls_has_real_rows(content: bytes) -> bool:
    """Detect whether an HTML-as-XLS response contains real holding rows."""
    import io
    for enc in ("utf-8", "euc-kr", "cp949", "utf-8-sig"):
        try:
            tables = pd.read_html(io.BytesIO(content), encoding=enc)
        except Exception:
            continue
        for table in tables:
            if any(_looks_like_tiger_data_row(row) for row in table.itertuples(index=False, name=None)):
                return True

    for enc in ("utf-8", "euc-kr", "cp949", "utf-8-sig"):
        text = content.decode(enc, errors="ignore")
        if "비중" in text and len(re.findall(r">\s*\d{6}\s*<", text)) > 0:
            return True
    return False

def _tiger_holdings_signature(content: bytes) -> tuple:
    """TIGER 응답의 (종목코드, 수량, 평가금액) 목록. 요청 시점마다 바뀌는 수익률 열은 뺀다."""
    import io
    for enc in ("utf-8", "euc-kr", "cp949"):
        try:
            tables = pd.read_html(io.BytesIO(content), encoding=enc)
        except Exception:
            continue
        rows = [
            tuple(str(v).strip() for v in (row[1], row[3], row[4]))
            for table in tables
            for row in table.itertuples(index=False, name=None)
            if _looks_like_tiger_data_row(row)
        ]
        if rows:
            return tuple(sorted(rows))
    return ()


def has_real_data(path: Path) -> bool:
    """엑셀 파일에 실제 데이터 행(비어있지 않은 행)이 있는지 확인.
    헤더만/헤더+빈행인 파일은 False. HTML-as-XLS(Tiger 등)도 지원.
    """
    if not path.exists():
        return False

    if path.suffix.lower() == ".json":
        try:
            rows = json.loads(path.read_text(encoding="utf-8"))
            return isinstance(rows, list) and any(
                isinstance(row, dict) and row.get("citmNm") for row in rows
            )
        except (OSError, UnicodeDecodeError, json.JSONDecodeError):
            return False

    if path.stat().st_size < MIN_VALID_SIZE:
        return False

    # HTML-as-XLS 감지 (미래에셋 TIGER 등: 파일 시작이 '<')
    with open(path, "rb") as f:
        head = f.read(8)
    if head[:1] == b"<":
        try:
            return _html_as_xls_has_real_rows(path.read_bytes())
        except Exception:
            return False

    # 진짜 Excel 바이너리
    try:
        engine = detect_engine(path)
        raw = pd.read_excel(path, header=None, engine=engine, nrows=20)
        # 비어있지 않은 행 수 계산
        non_empty = raw.dropna(how="all")
        # 제목행 + 헤더행 + 데이터행이 최소 3행이어야 실제 데이터로 판정
        # 제목+헤더만 있는 파일(2행)을 실제 데이터로 오판하는 버그 방지
        return len(non_empty) >= 3
    except Exception:
        return False

def download_tiger_post(key: str, d: date) -> tuple:
    """미래에셋 TIGER ETF 구성종목 엑셀 직접 POST 다운로드."""
    info = ETFS[key]
    api_url  = info["url"]       # POST 엔드포인트
    page_url = info["page_url"]  # Referer용 페이지 URL
    out = RAW / f"{key}_{d.isoformat()}.{info['ext']}"

    fix_date = d.strftime("%Y.%m.%d")  # "YYYY.MM.DD" 형식

    payload = {
        "ksdFund":   info["ksd_fund"],
        "startDate": "",
        "endDate":   "",
        "period":    "Week01",
        "fixDate":   fix_date,
        "order":     "SRD",
    }
    headers = {
        "User-Agent":   USER_AGENT,
        "Referer":      page_url,
        "Origin":       "https://investments.miraeasset.com",
        "Content-Type": "application/x-www-form-urlencoded",
    }

    log.info(f"  [TIGER] POST 다운로드 시작: fixDate={fix_date}")
    try:
        r = SESSION.post(api_url, data=payload, headers=headers, timeout=TIMEOUT)
        r.raise_for_status()

        ctype = r.headers.get("Content-Type", "").lower()
        size  = len(r.content)

        # 미래에셋은 Content-Type: application/vnd.ms-excel 이지만
        # 실제 파일 내용은 HTML 테이블 (매직바이트 없음) — 정상 동작임
        # text/html 이면서 작으면 에러 응답으로 판단
        if ctype.startswith("text/html") and size < 5000:
            log.warning(f"  [TIGER] HTML 에러 응답 (size={size}) — 해당 날짜 데이터 없음 가능성")
            return None, api_url

        if size < MIN_VALID_SIZE:
            log.warning(f"  [TIGER] 응답 너무 작음 (size={size})")
            return None, api_url

        # 빈 데이터 감지: 헤더만 있고 실제 종목 행이 없는 경우
        if not _html_as_xls_has_real_rows(r.content):
            log.warning(f"  [TIGER] {fix_date} 데이터 없음 (헤더만 반환) — 미래에셋 미업로드")
            return None, api_url

        # 미래에셋 서버는 아직 없는 날짜를 요청하면 빈 응답 대신 가장 최신 자료를 돌려준다.
        # 전 영업일 파일과 보유 내역이 완전히 같으면 그 날짜 자료가 아직 없는 것으로 본다.
        prev_file = RAW / f"{key}_{last_business_day(d, 1).isoformat()}.{info['ext']}"
        if prev_file.exists():
            sig = _tiger_holdings_signature(r.content)
            if sig and sig == _tiger_holdings_signature(prev_file.read_bytes()):
                log.warning(
                    f"  [TIGER] {fix_date} 응답이 전 영업일({prev_file.name})과 동일 "
                    "— 미업로드로 판단, 저장하지 않음"
                )
                return None, api_url

        out.write_bytes(r.content)
        log.info(f"  [TIGER] 다운로드 완료: {out.name} ({size:,} bytes, type={ctype})")
        return out, api_url

    except requests.RequestException as e:
        log.error(f"  [TIGER] POST 요청 실패: {e}")
        return None, api_url


def _extract_balanced_json(text: str, marker: str):
    """Next.js 스트림 문자열에서 marker 뒤의 JSON 객체 하나를 추출한다."""
    marker_pos = text.find(marker)
    if marker_pos < 0:
        return None
    start = text.find("{", marker_pos + len(marker))
    if start < 0:
        return None

    depth = 0
    in_string = False
    escaped = False
    for idx in range(start, len(text)):
        ch = text[idx]
        if in_string:
            if escaped:
                escaped = False
            elif ch == "\\":
                escaped = True
            elif ch == '"':
                in_string = False
            continue
        if ch == '"':
            in_string = True
        elif ch == "{":
            depth += 1
        elif ch == "}":
            depth -= 1
            if depth == 0:
                return json.loads(text[start:idx + 1])
    return None


def _parse_ds_official_fund(page_html: str) -> dict:
    """DS ETF 공식 페이지의 Next.js 스트림에서 fund 데이터를 읽는다."""
    pattern = re.compile(r"self\.__next_f\.push\((\[.*?\])\)</script>", re.S)
    for match in pattern.finditer(page_html):
        try:
            payload = json.loads(match.group(1))
        except json.JSONDecodeError:
            continue
        if not isinstance(payload, list) or len(payload) < 2 or not isinstance(payload[1], str):
            continue
        if '"fund":' not in payload[1]:
            continue
        fund = _extract_balanced_json(payload[1], '"fund":')
        if isinstance(fund, dict) and fund.get("latestHoldings"):
            return fund
    raise ValueError("DS 공식 페이지에서 구성종목 데이터를 찾지 못했습니다")


def _ds_rows_for_local_json(items: list) -> list[dict]:
    """DS 공식 페이지 필드명을 기존 FunETF JSON 파서 형식으로 맞춘다."""
    rows = []
    for item in items or []:
        if not isinstance(item, dict) or not item.get("name"):
            continue
        rows.append({
            "ticker": item.get("ticker"),
            "grpItmNo": item.get("ticker"),
            "citmNm": item.get("name"),
            "evP": item.get("weightPct"),
            "icuStkc": item.get("quantity"),
            "evAmt": item.get("marketValue"),
        })
    return rows


def download_ds_official_snapshot(key: str, force_refresh: bool = False):
    """DS 공식 페이지에서 최신일과 직전 영업일 PDF를 한 번에 저장한다."""
    info = ETFS[key]
    try:
        r = SESSION.get(
            info["url"],
            headers={"Accept": "text/html,application/xhtml+xml"},
            timeout=TIMEOUT,
        )
        r.raise_for_status()
        r.encoding = "utf-8"
        fund = _parse_ds_official_fund(r.text)

        # DS 페이지 날짜는 보유 기준일(종가일)이다. 다른 운용사와 맞추려고
        # 그 다음 영업일(PDF 적용일)로 바꿔 저장한다.
        latest_date = next_business_day(date.fromisoformat(fund["latestHoldingsDate"]))
        previous = (fund.get("periodHoldings") or {}).get("1d") or {}
        previous_date = next_business_day(date.fromisoformat(previous["date"]))
        snapshots = (
            (previous_date, _ds_rows_for_local_json(previous.get("items") or [])),
            (latest_date, _ds_rows_for_local_json(fund.get("latestHoldings") or [])),
        )
        for snapshot_date, rows in snapshots:
            if not rows:
                raise ValueError(f"{snapshot_date} 구성종목이 비어 있습니다")
            out = RAW / f"{key}_{snapshot_date.isoformat()}.{info['ext']}"
            if force_refresh or not has_real_data(out):
                out.write_text(
                    json.dumps(rows, ensure_ascii=False, indent=2),
                    encoding="utf-8",
                )
            log.info(f"  [DS 공식] 적용일 {snapshot_date}: {len(rows)}종목")
        return previous_date, latest_date
    except (requests.RequestException, ValueError, KeyError, OSError) as e:
        log.error(f"  [DS 공식] 구성종목 다운로드 실패: {e}")
        return None, None


def download_tiger_playwright(key: str, d: date) -> tuple:
    """Playwright로 미래에셋 TIGER ETF 구성종목 엑셀 다운로드."""
    info = ETFS[key]
    page_url = info["url"]
    out = RAW / f"{key}_{d.isoformat()}.{info['ext']}"

    try:
        from playwright.sync_api import sync_playwright
    except ImportError:
        log.error("  [TIGER] playwright 미설치. pip install playwright && playwright install chromium")
        return None, page_url

    log.info(f"  [TIGER] Playwright 브라우저 다운로드 시작: {d}")
    try:
        with sync_playwright() as pw:
            browser = pw.chromium.launch(headless=True)
            context = browser.new_context(
                user_agent=(
                    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                    "AppleWebKit/537.36 (KHTML, like Gecko) "
                    "Chrome/124.0.0.0 Safari/537.36"
                ),
                accept_downloads=True,
            )
            page = context.new_page()

            # 상세 페이지 로드
            page.goto(page_url, wait_until="networkidle", timeout=30_000)

            # 엑셀 다운로드 버튼 클릭 (구성종목 탭 내 다운로드 버튼)
            # 먼저 구성종목 탭이 있으면 클릭
            try:
                tab_sel = "a:has-text('구성종목'), button:has-text('구성종목'), li:has-text('구성종목')"
                if page.locator(tab_sel).count() > 0:
                    page.locator(tab_sel).first.click()
                    page.wait_for_timeout(1500)
            except Exception:
                pass

            # 엑셀 다운로드 버튼 탐색 (다양한 셀렉터 시도)
            dl_selectors = [
                "button:has-text('엑셀다운로드')",
                "a:has-text('엑셀다운로드')",
                "button:has-text('엑셀')",
                "a:has-text('엑셀')",
                "[onclick*='Excel'], [onclick*='excel'], [onclick*='download']",
                ".btn-excel, .excel-download, .download-excel",
            ]
            clicked = False
            for sel in dl_selectors:
                try:
                    loc = page.locator(sel)
                    if loc.count() > 0:
                        with page.expect_download(timeout=20_000) as dl_info:
                            loc.first.click()
                        download = dl_info.value
                        download.save_as(str(out))
                        log.info(f"  [TIGER] 다운로드 완료: {out.name}")
                        clicked = True
                        break
                except Exception as e:
                    log.debug(f"  [TIGER] 셀렉터 '{sel}' 실패: {e}")
                    continue

            if not clicked:
                # 마지막 수단: 네트워크 응답 인터셉트로 엑셀 URL 직접 포착
                log.info("  [TIGER] 버튼 클릭 실패 — 네트워크 인터셉트 방식 시도")
                captured = []
                def on_response(resp):
                    ct = resp.headers.get("content-type", "")
                    if "spreadsheet" in ct or "excel" in ct or "octet" in ct:
                        try:
                            body = resp.body()
                            if is_valid_excel_bytes(body):
                                captured.append(body)
                        except Exception:
                            pass
                page.on("response", on_response)
                # JS로 다운로드 함수 직접 호출 시도
                page.evaluate("() => { if(typeof excelDownload === 'function') excelDownload(); }")
                page.wait_for_timeout(3000)
                if captured:
                    out.write_bytes(captured[-1])
                    log.info(f"  [TIGER] 인터셉트 방식으로 저장: {out.name}")
                    clicked = True

            browser.close()

            if not clicked:
                log.error("  [TIGER] 모든 다운로드 방식 실패")
                return None, page_url

            if not is_valid_excel_file(out):
                log.warning(f"  [TIGER] 저장된 파일이 유효한 Excel이 아님 ({out.stat().st_size} bytes)")
                return None, page_url

            return out, page_url

    except Exception as e:
        log.error(f"  [TIGER] Playwright 다운로드 오류: {e}")
        return None, page_url


def download_file(key: str, d: date, force_refresh: bool = False):
    info = ETFS[key]

    if info["parser"] == "funetf":
        out = RAW / f"{key}_{d.isoformat()}.{info['ext']}"
        if out.exists() and not force_refresh and has_real_data(out):
            log.info(f"  [캐시] {out.name}")
            return out, info["page_url"]
        download_ds_official_snapshot(key, force_refresh=force_refresh)
        if out.exists() and has_real_data(out):
            return out, info["page_url"]
        log.warning(f"  [DS 공식] 요청 날짜({d}) 구성종목 없음")
        return None, info["page_url"]

    # TIGER: POST 직접 다운로드 (Playwright 불필요)
    if info["parser"] == "tiger":
        out = RAW / f"{key}_{d.isoformat()}.{info['ext']}"
        # 미래에셋은 HTML-as-XLS 방식이라 실제 종목 행까지 확인해야 함
        if out.exists() and not force_refresh:
            if has_real_data(out):
                log.info(f"  [캐시] {out.name}")
                return out, info["url"]
            log.warning(f"  [캐시 무효] {out.name} 실제 종목 데이터 없음 → 삭제 후 재다운로드")
            out.unlink()
        if out.exists():
            out.unlink()
        return download_tiger_post(key, d)

    url = info["url"].format(
        date_dash=d.strftime("%Y-%m-%d"),
        date_nodash=d.strftime("%Y%m%d"),
    )
    out = RAW / f"{key}_{d.isoformat()}.{info['ext']}"

    if out.exists() and not force_refresh:
        # Excel 형식만 정상이고 실제 종목 행이 없는 파일도 생길 수 있다.
        # 이런 캐시를 계속 재사용하면 해당 ETF가 매번 결과에서 누락되므로
        # 실제 데이터까지 확인한 뒤에만 캐시로 인정한다.
        if is_valid_excel_file(out) and has_real_data(out):
            log.info(f"  [캐시] {out.name}")
            return out, url
        log.warning(
            f"  [캐시 무효] {out.name} 손상·형식불일치 또는 실제 종목 데이터 없음 "
            "→ 삭제 후 재다운로드"
        )
        out.unlink()

    try:
        r = SESSION.get(url, timeout=TIMEOUT, headers={"Referer": url})
        r.raise_for_status()

        ctype = r.headers.get("Content-Type", "").lower()
        size  = len(r.content)

        # text/html이면서 작은 경우만 에러 응답으로 판단
        # (일부 사이트는 html-as-xls 방식으로 Excel 반환)
        if ctype.startswith("text/html") and size < 5000:
            log.warning(f"  [경고] {key} {d}: HTML 에러 응답 (size={size})")
            return None, url

        if size < MIN_VALID_SIZE:
            log.warning(f"  [경고] {key} {d}: 응답 너무 작음 (size={size})")
            return None, url

        # 매직바이트 확인 — HTML-as-XLS는 통과시킴
        if not is_valid_excel_bytes(r.content):
            # HTML 테이블 형태인지 2차 확인
            try:
                import io
                tables = pd.read_html(io.BytesIO(r.content), encoding="utf-8")
                if not tables or all(len(t) <= 3 for t in tables):
                    log.warning(f"  [경고] {key} {d}: 유효한 데이터 없음 (size={size}, type={ctype})")
                    return None, url
                log.info(f"  [다운로드] {key} {d}: HTML-as-XLS 방식 확인")
            except Exception:
                log.warning(f"  [경고] {key} {d}: 유효한 Excel 아님 (size={size}, type={ctype})")
                return None, url

        out.write_bytes(r.content)
        # 응답이 Excel 형식이어도 헤더만 들어 있으면 정상 데이터가 아니다.
        # 다음 실행에서 빈 파일이 캐시로 남지 않도록 즉시 제거한다.
        if not has_real_data(out):
            log.warning(f"  [경고] {key} {d}: 실제 종목 데이터 없음 — 캐시하지 않음")
            out.unlink()
            return None, url
        log.info(f"  [다운로드] {out.name} ({size:,} bytes)")
        return out, url
    except requests.RequestException as e:
        log.error(f"  [오류] {key} {d} 다운로드 실패: {e}")
        return None, url

# ── 파싱 공통 유틸 ────────────────────────────────────────────────────────────

def clean_col(s) -> str:
    return re.sub(r"\s+", "", str(s)).strip().lower()

def find_header_row(df_raw: pd.DataFrame) -> int:
    for i in range(min(15, len(df_raw))):
        txt = " ".join(str(x) for x in df_raw.iloc[i].tolist())
        if any(k in txt for k in ["종목", "종목명", "비중", "구성", "보유"]):
            return i
    return 0

def detect_engine(path: Path) -> str:
    with open(path, "rb") as f:
        sig = f.read(8)
    if sig[:4] == EXCEL_XLSX_MAGIC:
        return "openpyxl"
    if sig[:8] == EXCEL_XLS_MAGIC:
        return "xlrd"
    return "xlrd" if path.suffix.lower() == ".xls" else "openpyxl"

def find_name_col(columns):
    EXCLUDE = ["코드", "code", "번호", "ticker", "isin"]
    PRIORITY = ["종목명", "명칭", "name", "구성종목", "종목"]
    for key in PRIORITY:
        for c in columns:
            if key in c and not any(ex in c for ex in EXCLUDE):
                return c
    return None

def find_code_col(columns):
    PRIORITY = ["단축코드", "종목코드", "ticker", "isin", "code"]
    for key in PRIORITY:
        for c in columns:
            if key in c and "명" not in c:
                return c
    return None

def find_weight_col(columns):
    for key in ["비중", "구성비", "편입비", "weight"]:
        for c in columns:
            if key in c:
                return c
    return None

def find_quantity_col(columns):
    for key in ["보유수량", "수량", "주수", "좌수", "quantity", "shares"]:
        for c in columns:
            if key in c:
                return c
    return None

def clean_code(val) -> object:
    if pd.isna(val):
        return pd.NA
    # float(5930.0) → "5930" 으로 먼저 변환해야 정상 패딩 가능
    # str()로 변환하면 "5930.0"이 되어 isdigit() 실패 → 005930 대신 "5930.0" 반환하는 버그
    if isinstance(val, (int, float)) and not isinstance(val, bool):
        try:
            if float(val).is_integer():
                val = str(int(val))
        except (ValueError, OverflowError):
            pass
    s = str(val).strip()
    # 'A005930' → '005930' (코스닥 A 접두어 제거, 6자리 뒤에 올 때만)
    s = re.sub(r"^[Aa](?=\d{6}$)", "", s)
    if s in ("", "nan", "None", "0", "000000"):
        return pd.NA
    if re.fullmatch(r"\d{1,6}", s):
        return s.zfill(6)
    return s or pd.NA

def auto_scale_weights(weights: pd.Series, key: str) -> pd.Series:
    valid = weights.dropna()
    if len(valid) == 0:
        return weights
    total = valid.sum()
    if 0.5 < total < 2.0:
        log.info(f"  [{key}] 비중 합계 {total:.4f} → 소수 형태, x100 변환")
        return weights * 100
    if 50 < total < 200:
        log.info(f"  [{key}] 비중 합계 {total:.2f}% → 퍼센트 유지")
        return weights
    log.warning(f"  [{key}] 비중 합계 비정상 ({total}) — 변환 없이 사용")
    return weights

def _clean_out(out: pd.DataFrame) -> pd.DataFrame:
    SKIP = {"nan", "None", "", "합계", "총계", "NaN", "원화예금", "장내파생상품", "원화현금"}
    out = out[out["name"].notna()]
    out = out[~out["name"].isin(SKIP)]
    out = out[out["weight"].notna()]
    out = out[out["weight"] > 0]
    if "code" in out.columns and out["code"].notna().any():
        # 코드가 있는 행과 없는 행을 분리해서 각각 중복 제거
        # 분리하지 않으면 NA code끼리 동일로 취급되어 코드 없는 종목이 1개만 남는 버그 발생
        has_code_mask = out["code"].notna()
        coded   = out[has_code_mask].drop_duplicates(subset=["code"])
        uncoded = out[~has_code_mask].drop_duplicates(subset=["name"])
        out = pd.concat([coded, uncoded], ignore_index=True)
    else:
        out = out.drop_duplicates(subset=["name"])
    out = out.sort_values("weight", ascending=False, na_position="last").reset_index(drop=True)
    return out

def _build_output(df: pd.DataFrame, key: str) -> pd.DataFrame:
    name_col = find_name_col(df.columns)
    code_col = find_code_col(df.columns)
    weight_col = find_weight_col(df.columns)
    qty_col = find_quantity_col(df.columns)

    log.info(f"  [{key}] 매핑: name={name_col}, code={code_col}, weight={weight_col}, qty={qty_col}")

    if name_col is None:
        raise ValueError(f"[{key}] 종목명 컬럼 없음. 컬럼: {list(df.columns)}")

    out = pd.DataFrame()
    out["name"] = df[name_col].astype(str).str.strip()
    out["code"] = df[code_col].apply(clean_code) if code_col else pd.NA

    if weight_col:
        weight_raw = (
            df[weight_col].astype(str)
            .str.replace("%", "", regex=False)
            .str.replace(",", "", regex=False)
            .str.extract(r"([-+]?\d*\.?\d+)")[0]
            .astype(float)
        )
        out["weight"] = auto_scale_weights(weight_raw, key)
    else:
        out["weight"] = pd.NA

    if qty_col:
        out["quantity"] = pd.to_numeric(
            df[qty_col].astype(str).str.replace(",", "", regex=False),
            errors="coerce",
        )
    else:
        out["quantity"] = pd.NA

    return _clean_out(out)

# ── ETF별 정규화 ──────────────────────────────────────────────────────────────

def normalize_timefolio_excel(path: Path, key: str) -> pd.DataFrame:
    engine = detect_engine(path)
    raw = pd.read_excel(path, header=None, engine=engine)

    if len(raw) <= 1:
        log.info(f"  [{key}] 데이터 없음 (헤더만)")
        return pd.DataFrame(columns=["name", "code", "weight", "quantity"])

    h = find_header_row(raw)
    df = pd.read_excel(path, header=h, engine=engine)
    df.columns = [clean_col(c) for c in df.columns]
    log.info(f"  [{key}] header={h}, 컬럼: {list(df.columns)}")
    return _build_output(df, key)

def normalize_koact_excel(path: Path, key: str) -> pd.DataFrame:
    engine = detect_engine(path)
    log.info(f"  [{key}] 엔진: {engine}, 파일: {path.name}")

    try:
        df = pd.read_excel(path, header=2, engine=engine)
        df.columns = [clean_col(c) for c in df.columns]
        if find_name_col(df.columns) is None:
            raise ValueError("종목명 컬럼 없음 — 헤더 재탐색")
    except Exception as e:
        log.info(f"  [{key}] header=2 실패({e}), 헤더 자동 탐색")
        raw = pd.read_excel(path, header=None, engine=engine)
        h = find_header_row(raw)
        df = pd.read_excel(path, header=h, engine=engine)
        df.columns = [clean_col(c) for c in df.columns]

    log.info(f"  [{key}] 컬럼: {list(df.columns)}")
    return _build_output(df, key)

def _html_tables(path: Path):
    """lxml / html5lib / BeautifulSoup 순으로 HTML 테이블 파싱.
    lxml 또는 html5lib 없어도 BeautifulSoup(bs4)로 fallback.
    """
    last_err = None
    # ── 1차: pd.read_html (lxml or html5lib 필요) ──
    for enc in ("utf-8", "euc-kr", "cp949"):
        for flavor in ["lxml", "html5lib"]:
            try:
                tables = pd.read_html(path, encoding=enc, flavor=flavor)
                if tables:
                    log.info(f"  HTML 파싱 엔진: {flavor} / {enc}")
                    return tables
            except ImportError:
                last_err = f"{flavor} 미설치"
                continue
            except Exception:
                continue

    # flavor 없이 기본값 시도
    for enc in ("utf-8", "euc-kr", "cp949"):
        try:
            tables = pd.read_html(path, encoding=enc)
            if tables:
                log.info(f"  HTML 파싱 엔진: 기본값 / {enc}")
                return tables
        except ImportError:
            pass
        except Exception:
            continue

    # ── 2차 fallback: BeautifulSoup 직접 파싱 ──
    log.info("  HTML 파싱 fallback: BeautifulSoup 직접 파싱 시도")
    try:
        from bs4 import BeautifulSoup
        raw_bytes = path.read_bytes()
        for enc in ("utf-8", "euc-kr", "cp949", "utf-8-sig"):
            try:
                html_text = raw_bytes.decode(enc, errors="ignore")
                break
            except Exception:
                continue
        soup = BeautifulSoup(html_text, "html.parser")
        tables = []
        for tbl in soup.find_all("table"):
            rows = tbl.find_all("tr")
            if not rows:
                continue
            data = []
            for row in rows:
                cells = row.find_all(["td", "th"])
                data.append([c.get_text(strip=True) for c in cells])
            if data:
                max_cols = max(len(r) for r in data)
                # 열 수 맞추기
                data = [r + [""] * (max_cols - len(r)) for r in data]
                df_tbl = pd.DataFrame(data)
                tables.append(df_tbl)
        if tables:
            log.info(f"  BeautifulSoup 파싱 성공: {len(tables)}개 테이블")
            return tables
    except ImportError:
        log.warning("  bs4(BeautifulSoup) 미설치. pip install beautifulsoup4")
    except Exception as e:
        log.error(f"  BeautifulSoup 파싱 실패: {e}")

    raise ImportError(
        f"Tiger ETF 파싱 실패. 아래 중 하나를 설치하세요:\n"
        "  pip install lxml\n"
        "  pip install html5lib\n"
        "  pip install beautifulsoup4"
    )


def normalize_tiger_excel(path: Path, key: str) -> pd.DataFrame:
    """미래에셋 TIGER ETF HTML-as-XLS 전용 파서.

    TIGER 파일 고정 컬럼 순서 (헤더 행 기준):
      idx 0: No          (행 번호 — weight 아님!)
      idx 1: 종목코드
      idx 2: 종목명
      idx 3: 수량(주)
      idx 4: 평가금액(원)
      idx 5: 비중(%)     ← 반드시 idx 5 고정
      idx 6~: 기타

    ★ 컬럼명 자동탐색 완전 제거 → 무조건 인덱스 기반 강제 지정.
       인코딩 깨짐/컬럼명 오인식으로 No(0,1,2,...)가 비중으로
       잘못 매핑되는 버그를 근본 차단.
    """
    log.info(f"  [{key}] 파일: {path.name} ({path.stat().st_size:,} bytes)")

    # TIGER 고정 컬럼 순서 (인덱스 → 표준 컬럼명)
    TIGER_FIXED = {
        0: "no",
        1: "종목코드",
        2: "종목명",
        3: "수량(주)",
        4: "평가금액(원)",
        5: "비중(%)",
    }

    try:
        # ── 테이블 파싱 (lxml → html5lib → BeautifulSoup 순) ──────────────
        tables = _html_tables(path)
        if not tables:
            raise ValueError("HTML 테이블 없음")

        # 가장 행이 많은 테이블 = 구성종목 테이블
        raw = max(tables, key=lambda t: len(t))
        log.info(f"  [{key}] raw shape={raw.shape}")

        # ── 헤더 행 위치 탐색 ─────────────────────────────────────────────
        header_row = None

        # 방법 1: "No" AND ("종목" OR "%") 키워드가 같은 행에 존재 (정상 인코딩)
        for i in range(min(10, len(raw))):
            row_vals = [str(x) for x in raw.iloc[i].tolist()]
            has_no  = any(v.strip() in ("No", "NO", "no", "번호") for v in row_vals)
            has_wgt = any("비중" in v or "%" in v or "weight" in v.lower() for v in row_vals)
            has_nm  = any("종목" in v or "name" in v.lower() for v in row_vals)
            if (has_no or has_nm) and has_wgt:
                header_row = i
                log.info(f"  [{key}] 헤더 탐색 성공: row[{i}] = {row_vals}")
                break

        # 방법 2: non-empty 셀 4개 이상인 첫 번째 행 (인코딩 깨짐 대비)
        if header_row is None:
            for i in range(min(10, len(raw))):
                non_empty = sum(
                    1 for v in raw.iloc[i].tolist()
                    if str(v).strip() not in ("", "nan", "None")
                )
                if non_empty >= 4:
                    header_row = i
                    log.warning(f"  [{key}] 키워드 탐색 실패 → non-empty 기준 row[{i}] 사용")
                    break

        # 방법 3: TIGER 구조 기본값 row[2]
        if header_row is None:
            header_row = 2
            log.warning(f"  [{key}] 헤더 탐색 전부 실패 → row[2] 기본값 적용")

        # ── 데이터 추출 (헤더 행 다음 행부터) ───────────────────────────
        df = raw.iloc[header_row + 1:].copy().reset_index(drop=True)
        n_cols = len(df.columns)
        log.info(f"  [{key}] 데이터 {len(df)}행, 컬럼수 {n_cols}")
        if df.empty:
            log.warning(f"  [{key}] 실제 종목 데이터 없음 (헤더만 있는 TIGER 파일)")
            return pd.DataFrame(columns=["name", "code", "weight", "quantity"])

        # ── 컬럼명 무조건 강제 지정 ───────────────────────────────────────
        # ※ 조건부(has_korean 등) 적용 완전 제거.
        #   인코딩 상태와 무관하게 항상 인덱스 기반으로 고정.
        forced_cols = []
        for ci in range(n_cols):
            if ci in TIGER_FIXED:
                forced_cols.append(clean_col(TIGER_FIXED[ci]))
            else:
                forced_cols.append(f"extra_{ci}")
        df.columns = forced_cols
        log.info(f"  [{key}] 컬럼 강제 지정 완료: {forced_cols}")

        # ── 검증: 비중(%) 컬럼 반드시 존재해야 함 ───────────────────────
        weight_check = clean_col("비중(%)")
        if weight_check not in df.columns:
            log.error(f"  [{key}] 비중(%) 컬럼 없음 — 컬럼 수({n_cols})가 6 미만일 수 있음")
            return pd.DataFrame(columns=["name", "code", "weight", "quantity"])

        # ── 디버그: 종목명·비중 상위 3행 출력 ───────────────────────────
        nm_col = clean_col("종목명")
        wt_col = clean_col("비중(%)")
        try:
            log.info("  [" + key + "] 파싱 결과 head(3):\n" + df[[nm_col, wt_col]].head(3).to_string())
        except Exception:
            log.info("  [" + key + "] head(3):\n" + df.head(3).to_string())

    except Exception as e:
        log.error(f"  [{key}] TIGER 파싱 실패: {e}")
        return pd.DataFrame(columns=["name", "code", "weight", "quantity"])

    return _build_output(df, key)


def _normalize_tiger_excel_UNUSED_ALIASES(path, key, df):
    """(보존용) 구 ALIASES 방식 — 현재 미사용"""
    ALIASES = {
        "code":   ["종목코드", "단축코드", "코드", "ticker", "code"],
        "name":   ["종목명", "종목", "name"],
        "qty":    ["수량(주)", "수량", "보유수량", "주수", "quantity"],
        "weight": ["비중(%)", "비중", "편입비중", "구성비", "weight"],
    }

    def pick_col(aliases):
        for alias in aliases:
            target = clean_col(alias)
            for col in df.columns:
                cc = clean_col(col)
                if target == cc or target in cc:
                    return col
        return None

    code_col   = pick_col(ALIASES["code"])   or find_code_col(df.columns)
    name_col   = pick_col(ALIASES["name"])   or find_name_col(df.columns)
    qty_col    = pick_col(ALIASES["qty"])    or find_quantity_col(df.columns)
    weight_col = pick_col(ALIASES["weight"]) or find_weight_col(df.columns)

    log.info(f"  [{key}] 매핑: name={name_col}, code={code_col}, weight={weight_col}, qty={qty_col}")

    if name_col is None:
        raise ValueError(f"[{key}] 종목명 컬럼 없음. 컬럼: {list(df.columns)}")

    out = pd.DataFrame()
    out["name"] = df[name_col].astype(str).str.strip()
    out["code"] = df[code_col].apply(clean_code) if code_col else pd.NA

    if weight_col:
        weight_raw = (
            df[weight_col].astype(str)
            .str.replace("%", "", regex=False)
            .str.replace(",", "", regex=False)
            .str.extract(r"([-+]?\d*\.?\d+)")[0]
            .astype(float)
        )
        out["weight"] = auto_scale_weights(weight_raw, key)
    else:
        out["weight"] = pd.NA

    if qty_col:
        out["quantity"] = pd.to_numeric(
            df[qty_col].astype(str).str.replace(",", "", regex=False),
            errors="coerce",
        )
    else:
        out["quantity"] = pd.NA

    return _clean_out(out)


def normalize_file(key: str, path: Path) -> pd.DataFrame:
    if path is None:
        raise ValueError(f"[{key}] 파일 경로가 None")
    if not path.exists():
        raise FileNotFoundError(f"[{key}] 파일 없음: {path}")
    parser = ETFS[key]["parser"]
    if parser == "timefolio":
        return normalize_timefolio_excel(path, key)
    if parser == "koact":
        return normalize_koact_excel(path, key)
    if parser == "tiger":
        return normalize_tiger_excel(path, key)
    if parser == "funetf":
        rows = json.loads(path.read_text(encoding="utf-8"))
        df = pd.DataFrame(rows)
        if df.empty:
            return pd.DataFrame(columns=["code", "name", "weight", "quantity"])
        out = pd.DataFrame()
        ticker = df.get("ticker", pd.Series(index=df.index, dtype="object"))
        group_code = df.get("grpItmNo", pd.Series(index=df.index, dtype="object"))
        out["code"] = ticker.where(ticker.notna() & ticker.astype(str).str.strip().ne(""), group_code)
        out["name"] = df.get("citmNm", pd.Series(index=df.index, dtype="object"))
        out["weight"] = pd.to_numeric(df.get("evP"), errors="coerce")
        out["quantity"] = pd.to_numeric(df.get("icuStkc"), errors="coerce")
        return _clean_out(out)
    raise ValueError(f"알 수 없는 parser: {parser}")

# ── 비교 & txt/csv 리포트 ─────────────────────────────────────────────────────

def _make_match_key(df: pd.DataFrame) -> pd.Series:
    key = "N:" + df["name"].astype(str)
    if "code" in df.columns:
        mask = df["code"].notna()
        key = key.copy()
        key.loc[mask] = "C:" + df.loc[mask, "code"].astype(str)
    return key

FULL_LIST_MIN_WEIGHT = 95.0  # 그날 목록의 비중 합계가 이 이상일 때만 전체 구성 목록으로 본다


def _weight_sum(df: pd.DataFrame) -> float:
    return float(pd.to_numeric(df.get("weight"), errors="coerce").sum()) if "weight" in df.columns else 0.0


def compare(prev_df: pd.DataFrame, curr_df: pd.DataFrame):
    prev_df = prev_df.copy()
    curr_df = curr_df.copy()
    # 목록에 없는 종목을 0(신규 편입·전량 제외)으로 보려면 그날 자료가 전체 구성 목록이어야 한다.
    # 부분 목록이면 없는 쪽 비중·수량은 미확인(NaN)으로 남긴다.
    prev_full = _weight_sum(prev_df) >= FULL_LIST_MIN_WEIGHT
    curr_full = _weight_sum(curr_df) >= FULL_LIST_MIN_WEIGHT
    if not (prev_full and curr_full):
        log.warning(f"  부분 목록 가능성: 비중 합계 전일 {_weight_sum(prev_df):.2f}% / "
                    f"당일 {_weight_sum(curr_df):.2f}% → 목록에 없는 종목을 0으로 보지 않음")
    prev_df["listed"] = True
    curr_df["listed"] = True

    has_code = (
        "code" in prev_df.columns and "code" in curr_df.columns
        and prev_df["code"].notna().any() and curr_df["code"].notna().any()
    )

    if has_code:
        log.info("  매칭 키: 종목코드 우선 (없으면 종목명 fallback)")
        prev_df["__key"] = _make_match_key(prev_df)
        curr_df["__key"] = _make_match_key(curr_df)
        merged = prev_df.merge(curr_df, on="__key", how="outer", suffixes=("_prev", "_curr"))
        merged["name"] = merged["name_curr"].fillna(merged["name_prev"])
        merged["code"] = merged["code_curr"].fillna(merged["code_prev"])
        merged = merged.drop(columns=["__key", "name_prev", "name_curr", "code_prev", "code_curr"])
    else:
        log.warning("  매칭 키: 종목명 (코드 없음 — 오탐 가능)")
        for c in ["code"]:
            if c in prev_df.columns:
                prev_df = prev_df.drop(columns=[c])
            if c in curr_df.columns:
                curr_df = curr_df.drop(columns=[c])
        merged = prev_df.merge(curr_df, on="name", how="outer", suffixes=("_prev", "_curr"))

    merged["listed_prev"] = merged["listed_prev"].fillna(False).astype(bool)
    merged["listed_curr"] = merged["listed_curr"].fillna(False).astype(bool)

    def fill_absent(col: str, listed: str, full: bool) -> None:
        # 목록에 있는 종목의 빈 값은 그대로 두고, 목록에 없는 종목만 전체 목록일 때 0으로 채운다
        merged[col] = pd.to_numeric(merged[col], errors="coerce")
        if full:
            merged.loc[~merged[listed], col] = 0.0

    fill_absent("weight_prev", "listed_prev", prev_full)
    fill_absent("weight_curr", "listed_curr", curr_full)
    merged["change"] = merged["weight_curr"] - merged["weight_prev"]

    # 컬럼 존재 여부만 확인하면 안 됨: _build_output()이 데이터 없어도 quantity=pd.NA 컬럼을 생성하므로
    # 컬럼이 항상 존재해 has_qty가 항상 True가 되는 버그 발생 → 실제 값 존재 여부까지 확인
    has_qty = (
        "quantity_prev" in merged.columns
        and "quantity_curr" in merged.columns
        and merged["quantity_prev"].notna().any()
        and merged["quantity_curr"].notna().any()
    )
    if has_qty:
        fill_absent("quantity_prev", "listed_prev", prev_full)
        fill_absent("quantity_curr", "listed_curr", curr_full)
        # 전후 수량이 모두 숫자일 때만 변화가 산출되고, 하나라도 없으면 NaN(수량 확인 불가)
        merged["quantity_change"] = merged["quantity_curr"] - merged["quantity_prev"]
        # 전일 수량 0은 증감률을 정의할 수 없으므로 신규로 별도 표시한다.
        merged["quantity_change_pct"] = (
            merged["quantity_change"] / merged["quantity_prev"].where(merged["quantity_prev"] > 0) * 100
        )

    added = merged[(merged["weight_prev"] == 0) & (merged["weight_curr"] > 0)].copy()
    removed = merged[(merged["weight_prev"] > 0) & (merged["weight_curr"] == 0)].copy()
    changed = merged[(merged["weight_prev"] > 0) & (merged["weight_curr"] > 0)].copy()

    inc = merged[merged["change"] > 0].sort_values("change", ascending=False).head(5)
    dec = merged[merged["change"] < 0].sort_values("change", ascending=True).head(5)

    qty_inc = qty_dec = pd.DataFrame()
    if has_qty:
        qty_changed = merged[merged["quantity_change"].notna() & (merged["quantity_change"] != 0)]
        qty_inc = qty_changed[qty_changed["quantity_change"] > 0] \
            .sort_values("change", ascending=False).head(5)
        qty_dec = qty_changed[qty_changed["quantity_change"] < 0] \
            .sort_values("change", ascending=True).head(5)

    return merged.sort_values("change", ascending=False), added, removed, inc, dec, qty_inc, qty_dec, has_qty

def _fmt_qty(row, has_qty) -> str:
    if not has_qty:
        return ""
    qc = row.get("quantity_change")
    if pd.isna(qc) or qc == 0:
        return ""
    return f" [수량 {qc:+,.0f}주]"


def _fmt_w(v) -> str:
    return "미산출" if pd.isna(v) else f"{v:.4f}%"


def _fmt_qty_pct(row) -> str:
    pct = row.get("quantity_change_pct")
    if pd.notna(pct):
        return f"{pct:+.2f}%"
    if row.get("quantity_prev") == 0 and row.get("quantity_curr", 0) > 0:
        return "신규"
    return "계산 불가"

def write_report(key, prev_d, curr_d, curr_df, added, removed, inc, dec,
                 qty_inc, qty_dec, urls, has_qty):
    path = REPORTS / f"report_{key}_{curr_d.isoformat()}.txt"
    lines = [
        f"[{ETFS[key]['name']}] {prev_d.isoformat()} → {curr_d.isoformat()}",
        f"전일 다운로드: {urls[0]}",
        f"당일 다운로드: {urls[1]}",
        "",
    ]

    lines.append("[오늘 TOP10]")
    for _, r in curr_df.head(10).iterrows():
        w = "-" if pd.isna(r["weight"]) else f"{r['weight']:.4f}%"
        lines.append(f"- {r['name']}: {w}")

    lines.append("\n[신규 편입]")
    if len(added) == 0:
        lines.append("- 없음")
    else:
        for _, r in added.iterrows():
            lines.append(f"- {r['name']}: {r['weight_curr']:.4f}%{_fmt_qty(r, has_qty)}")

    lines.append("\n[제외 종목]")
    if len(removed) == 0:
        lines.append("- 없음")
    else:
        for _, r in removed.iterrows():
            lines.append(f"- {r['name']}: {r['weight_prev']:.4f}%{_fmt_qty(r, has_qty)}")

    lines.append("\n[비중 확대 TOP5]")
    if len(inc) == 0:
        lines.append("- 없음")
    else:
        for _, r in inc.iterrows():
            lines.append(
                f"- {r['name']}: {r['weight_prev']:.4f}% → {r['weight_curr']:.4f}% "
                f"({r['change']:+.4f}%p){_fmt_qty(r, has_qty)}"
            )

    lines.append("\n[비중 축소 TOP5]")
    if len(dec) == 0:
        lines.append("- 없음")
    else:
        for _, r in dec.iterrows():
            lines.append(
                f"- {r['name']}: {r['weight_prev']:.4f}% → {r['weight_curr']:.4f}% "
                f"({r['change']:+.4f}%p){_fmt_qty(r, has_qty)}"
            )

    if has_qty:
        # '실제 매수/매도'는 오해 소지가 있음: ETF 설정좌수 증가 시 비중 불변이어도 모든 종목 수량이 늘어남
        # → '보유수량 증가/감소'로 명칭 변경
        lines.append("\n[수량 증가 종목의 비중 변화 TOP5]")
        if len(qty_inc) == 0:
            lines.append("- 없음")
        else:
            for _, r in qty_inc.iterrows():
                lines.append(
                    f"- {r['name']}: 비중 {_fmt_w(r['weight_prev'])} → {_fmt_w(r['weight_curr'])} "
                    f"({'' if pd.isna(r['change']) else format(r['change'], '+.4f') + '%p'}), "
                    f"수량 {r['quantity_prev']:,.0f} → {r['quantity_curr']:,.0f}주"
                )

        lines.append("\n[수량 감소 종목의 비중 변화 TOP5]")
        if len(qty_dec) == 0:
            lines.append("- 없음")
        else:
            for _, r in qty_dec.iterrows():
                lines.append(
                    f"- {r['name']}: 비중 {_fmt_w(r['weight_prev'])} → {_fmt_w(r['weight_curr'])} "
                    f"({'' if pd.isna(r['change']) else format(r['change'], '+.4f') + '%p'}), "
                    f"수량 {r['quantity_prev']:,.0f} → {r['quantity_curr']:,.0f}주"
                )

    path.write_text("\n".join(lines), encoding="utf-8")
    return path

# ══════════════════════════════════════════════════════════════════════════
# HTML 리포트 생성
# ══════════════════════════════════════════════════════════════════════════

def write_combined_report(report_paths: dict, curr_d: date) -> Path:
    """Combine only reports produced by this run; preserve each actual date."""
    lines = ["ETF 구성 변화 통합본", f"실행 기준일: {curr_d.isoformat()}",
             "ETF별 실제 비교 날짜는 각 항목 첫 줄을 확인하세요.",
             "개별 보고서 원문을 통합한 자료입니다.", ""]
    for key, info in ETFS.items():
        lines.append("=" * 72)
        if key not in report_paths:
            lines.extend([f"[{info['name']}] 이번 실행 보고서 없음 (처리 실패 또는 자료 부족)", ""])
            continue
        path = Path(report_paths[key])
        lines.extend([f"원본 파일: {path.name}", "",
                      path.read_text(encoding="utf-8-sig").rstrip(), ""])
    path = REPORTS / f"ETF_통합보고서_{curr_d.isoformat()}.txt"
    path.write_text("\n".join(lines), encoding="utf-8-sig")
    return path


CASH_NAMES = {"현금", "현금성자산", "원화현금", "원화예금", "장내파생상품"}


def build_html_data(merged_full: pd.DataFrame, curr_df: pd.DataFrame,
                    has_qty: bool) -> dict:
    """HTML 렌더링용 데이터 빌드 — 신규/제외도 비중 변화에 포함"""
    m = merged_full.copy()
    m = m[~m["name"].astype(str).isin(CASH_NAMES)]  # 현금 행 제외
    curr_df = curr_df[~curr_df["name"].astype(str).isin(CASH_NAMES)]
    added_df   = m[(m["weight_prev"] == 0) & (m["weight_curr"] > 0)]
    removed_df = m[(m["weight_prev"] > 0) & (m["weight_curr"] == 0)]

    def row_dict(r):
        d = {"n": str(r["name"]),
             "p": float(r["weight_prev"]),
             "c": float(r["weight_curr"]),
             "d": float(r["change"])}
        if has_qty:
            qc = r.get("quantity_change", 0)
            if pd.notna(qc) and qc != 0:
                d["dq"] = int(qc)
            qp_, qc_ = r.get("quantity_prev"), r.get("quantity_curr")
            if pd.notna(qp_) and pd.notna(qc_):
                d["qp"], d["qc"] = int(qp_), int(qc_)
        return d

    up = [row_dict(r) for _, r in
          m[m["change"] > 0].sort_values("change", ascending=False).head(10).iterrows()]
    dn = [row_dict(r) for _, r in
          m[m["change"] < 0].sort_values("change").head(10).iterrows()]

    top_all = [{"n": str(r["name"]), "w": round(float(r["weight"]), 2)}
               for _, r in curr_df.iterrows() if pd.notna(r["weight"])]

    def nd_entry(r, w_col, qty_col):
        return {
            "n":   str(r["name"]),
            "qty": int(r[qty_col]) if has_qty and pd.notna(r.get(qty_col)) else None,
            "w":   round(float(r[w_col]), 2),
        }

    added = [nd_entry(r, "weight_curr", "quantity_curr")
             for _, r in added_df.iterrows()
             if str(r["name"]) not in ("현금", "현금성자산", "nan")]
    removed = [nd_entry(r, "weight_prev", "quantity_prev")
               for _, r in removed_df.iterrows()
               if str(r["name"]) not in ("현금", "현금성자산", "nan")]

    qty_chg = []
    if has_qty:
        qc = m[m["quantity_change"].fillna(0) != 0]
        for _, r in qc.sort_values("quantity_change", ascending=False).iterrows():
            qty_chg.append({
                "n": str(r["name"]), "dq": int(r["quantity_change"]),
                "qp": int(r["quantity_prev"]), "qc": int(r["quantity_curr"]),
                "p": _num(r["weight_prev"]), "c": _num(r["weight_curr"]),
                "d": _num(r["change"]),
                "pct": (round(float(r["quantity_change_pct"]), 2)
                        if pd.notna(r["quantity_change_pct"]) else None),
            })

    # 요약 통계
    n_prev = int((m["weight_prev"] > 0).sum())
    n_curr = int((m["weight_curr"] > 0).sum())

    return {
        "up": up, "dn": dn, "top_all": top_all,
        "added": added, "removed": removed,
        "qty_chg": qty_chg,
        "n_prev": n_prev, "n_curr": n_curr,
        "n_added": len(added), "n_removed": len(removed),
        "n_qty_chg": len(qty_chg),
        "max_up": up[0] if up else None,
        "max_dn": dn[0] if dn else None,
        "top1": top_all[0] if top_all else None,
        "top2": top_all[1] if len(top_all) > 1 else None,
        "view": _build_view_data(merged_full, curr_df, has_qty),
    }


def _num(v):
    """NaN은 JSON에 넣을 수 없으므로 None(미산출)으로 바꾼다."""
    return None if v is None or pd.isna(v) else float(v)


def _is_cash(name: str) -> bool:
    return name in CASH_NAMES or "현금" in name


def _build_view_data(merged: pd.DataFrame, curr_df: pd.DataFrame, has_qty: bool) -> dict:
    """새 화면용 전체 데이터. 종목을 자르지 않고, 결측은 None으로 남긴다."""
    rows = []
    for _, r in merged.iterrows():
        name = str(r["name"])
        if _is_cash(name) or name == "nan":
            continue
        code = r.get("code")
        key = f"C:{code}" if pd.notna(code) and str(code).strip() else f"N:{name}"
        p, c = _num(r["weight_prev"]), _num(r["weight_curr"])
        qp = _num(r.get("quantity_prev")) if has_qty else None
        qc = _num(r.get("quantity_curr")) if has_qty else None
        dq = qc - qp if qp is not None and qc is not None else None
        rows.append({
            "n": name, "k": key, "p": p, "c": c,
            "d": c - p if p is not None and c is not None else None,
            "qp": qp, "qc": qc, "dq": dq,
            "pct": dq / qp * 100 if dq is not None and qp else None,
            "new": not bool(r["listed_prev"]), "gone": not bool(r["listed_curr"]),
        })

    known = [x for x in rows if x["d"] is not None]
    up = sorted([x for x in known if x["d"] > 0], key=lambda x: -x["d"])
    dn = sorted([x for x in known if x["d"] < 0], key=lambda x: x["d"])
    # 수량 변화: 전후 수량이 모두 확인된 행만 분류. 증감률 순, 신규 편입·전량 제외(증감률 없음) 먼저
    q_up = sorted([x for x in rows if x["dq"] is not None and x["dq"] > 0],
                  key=lambda x: (x["pct"] is not None, -(x["pct"] or 0)))
    q_dn = sorted([x for x in rows if x["dq"] is not None and x["dq"] < 0],
                  key=lambda x: (x["pct"] is not None, x["pct"] or 0))

    holdings = curr_df[~curr_df["name"].astype(str).map(_is_cash)].copy()
    holdings["weight"] = pd.to_numeric(holdings["weight"], errors="coerce")
    holdings = holdings[holdings["weight"].notna()].sort_values("weight", ascending=False)
    top = [{"n": str(r["name"]), "w": float(r["weight"]),
            "q": _num(r.get("quantity")) if "quantity" in holdings.columns else None}
           for _, r in holdings.iterrows()]

    return {
        "up": up, "dn": dn, "same": len(known) - len(up) - len(dn),
        "unknownW": [x for x in rows if x["d"] is None],
        "axis": max([max(x["p"], x["c"]) for x in up + dn] or [1.0]),
        "qUp": q_up, "qDn": q_dn,
        "qUnknown": [x["n"] for x in rows if has_qty and x["dq"] is None],
        "qSame": sum(1 for x in rows if x["dq"] == 0),
        "hasQty": bool(has_qty),
        "top": top,
        "byName": any(x["k"].startswith("N:") for x in rows),
        "psum": round(float(merged.loc[merged["listed_prev"], "weight_prev"].sum()), 2),
        "csum": round(float(merged.loc[merged["listed_curr"], "weight_curr"].sum()), 2),
        "nPrev": sum(1 for x in rows if not x["new"]),
        "nCurr": sum(1 for x in rows if not x["gone"]),
        "qtyByKey": {x["k"]: x["dq"] for x in rows},
        "nameByKey": {x["k"]: x["n"] for x in rows},
    }

HTML_CSS = """<style>
:root{
  --bg:#f6f7f9; --card:#fff; --ink:#1b1f24; --sub:#5d6670; --line:#e3e6ea;
  --track:#eef1f4; --bar:#3b7ddd; --tick:#1b1f24; --accent:#2f6fd0;
  --up:#d6403a; --dn:#2f6fd0; --flat:#7a838c; --soft:#eef3fa;
  --chip-up:#fdecea; --chip-dn:#e8f0fc; --chip-flat:#f0f2f4; --chip-na:#fff4dc; --na:#9a6a00;
  --new:#e8590c; --new-bg:#fff4e6;
}
@media (prefers-color-scheme: dark){
  :root:not([data-theme="light"]){
    --bg:#121417; --card:#1b1e22; --ink:#e8eaed; --sub:#9aa3ad; --line:#2c3137;
    --track:#262a30; --bar:#5b95ec; --tick:#e8eaed; --accent:#6aa0f5;
    --up:#ff6b63; --dn:#6aa0f5; --flat:#8f98a2; --soft:#20262e;
    --chip-up:#3a1f1e; --chip-dn:#1c2a40; --chip-flat:#262a30; --chip-na:#3a2f14; --na:#e3b64c;
    --new:#ff8c3a; --new-bg:#33241a;
  }
}
*{box-sizing:border-box}
body{margin:0;background:var(--bg);color:var(--ink);
  font-family:'Pretendard',-apple-system,"Malgun Gothic","Apple SD Gothic Neo",system-ui,sans-serif;
  font-size:14px;line-height:1.4;font-variant-numeric:tabular-nums}
.wrap{max-width:1100px;margin:0 auto;padding:16px}
header{display:flex;align-items:baseline;gap:10px;margin-bottom:12px}
h1{font-size:20px;margin:0}
.date{color:var(--sub);font-size:13px}
.etfs{display:flex;flex-wrap:wrap;gap:6px;margin-bottom:10px}
.etfs button{border:1px solid var(--line);background:var(--card);color:var(--ink);
  padding:7px 12px;border-radius:999px;font:inherit;cursor:pointer}
.etfs button.on{background:var(--ink);color:var(--bg);border-color:var(--ink);font-weight:600}
.etfs.dim button.on{background:var(--card);color:var(--ink);border-color:var(--line);font-weight:400}
.sel{display:flex;flex-wrap:wrap;align-items:baseline;gap:4px 10px;margin:4px 0 4px;min-height:24px}
.etfs button:disabled{opacity:.6;cursor:not-allowed}
.seg[hidden]{display:none}
.etfs .lag{font-size:11px;color:var(--na);margin-left:2px}
.sel b{font-size:16px}
.sel .span{color:var(--sub)}
.tabs{display:flex;gap:2px;border-bottom:1px solid var(--line);margin-bottom:12px;overflow-x:auto}
.tabs button{border:0;background:none;color:var(--sub);font:inherit;padding:9px 10px;cursor:pointer;
  border-bottom:2px solid transparent;white-space:nowrap}
.tabs button.on{color:var(--ink);font-weight:600;border-bottom-color:var(--accent)}
.tabs button:disabled{color:var(--line);cursor:not-allowed}
.legend{color:var(--sub);font-size:12px;margin-bottom:12px;display:flex;flex-wrap:wrap;gap:4px 14px;align-items:center}
.lg-bar{display:inline-block;width:18px;height:8px;background:var(--bar);border-radius:2px;vertical-align:middle;margin-right:4px}
.lg-tick{display:inline-block;width:2px;height:12px;background:var(--tick);vertical-align:middle;margin-right:4px}
.cols{display:grid;grid-template-columns:1fr;gap:12px}
@media (min-width:900px){.cols{grid-template-columns:1fr 1fr}}
.panel{background:var(--card);border:1px solid var(--line);border-radius:10px;padding:10px 12px}
.panel h2{font-size:15px;margin:2px 0 6px;display:flex;justify-content:space-between;gap:8px}
.panel h2 .cnt{color:var(--sub);font-weight:400;font-size:13px}
.panel.up h2 span:first-child{color:var(--up)}
.panel.dn h2 span:first-child{color:var(--dn)}
.row{padding:8px 0;border-top:1px solid var(--line)}
.row:first-of-type{border-top:0}
.l1,.l3{display:flex;justify-content:space-between;align-items:center;gap:8px}
.nm{font-weight:600;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;min-width:0}
.rk{color:var(--sub);font-weight:400;margin-right:6px}
.dl{font-weight:700;white-space:nowrap}
.dl.u{color:var(--up)} .dl.d{color:var(--dn)}
.track{position:relative;height:8px;background:var(--track);border-radius:4px;margin:5px 0}
.fill{position:absolute;left:0;top:0;bottom:0;background:var(--bar);border-radius:4px}
.tick{position:absolute;top:-3px;bottom:-3px;width:2px;background:var(--tick);margin-left:-1px}
.l3{color:var(--sub);font-size:12.5px}
.chip{font-size:12px;padding:1px 7px;border-radius:5px;white-space:nowrap}
.chip.u{background:var(--chip-up);color:var(--up)}
.chip.d{background:var(--chip-dn);color:var(--dn)}
.chip.f{background:var(--chip-flat);color:var(--flat)}
.chip.na{background:var(--chip-na);color:var(--na)}
.empty{color:var(--sub);padding:12px 0}
.extra{margin-top:12px;color:var(--sub);font-size:13px}
/* 신규 편입은 한눈에 보이게: 배지 + 연한 배경 + 왼쪽 띠, 상단 한 줄 요약 */
.row.is-new{background:var(--new-bg);box-shadow:inset 3px 0 0 var(--new);padding-left:10px;padding-right:6px;border-radius:6px}
.badge{display:inline-block;font-size:11px;font-weight:700;padding:1px 6px;border-radius:4px;margin-right:6px;vertical-align:1px}
.badge.new{background:var(--new);color:#fff}
.badge.gone{border:1px solid var(--flat);color:var(--flat)}
.strip{display:flex;flex-wrap:wrap;align-items:baseline;gap:4px 8px;margin:0 0 10px;padding:8px 12px;border-radius:8px;font-size:13px}
.strip.new{background:var(--new-bg);border:1px solid var(--new)}
.strip.gone{background:var(--card);border:1px solid var(--line);color:var(--sub)}
.strip b{white-space:nowrap}
.strip.new b{color:var(--new)}
.strip span{white-space:nowrap}
.str{height:5px;background:var(--track);border-radius:3px;margin:4px 0 3px;overflow:hidden}
.sfill{height:100%;border-radius:3px}
.sfill.u{background:var(--up)} .sfill.d{background:var(--dn)}
.rt{white-space:nowrap}
.sc.u{color:var(--up)} .sc.d{color:var(--dn)}
body.telegram-shot #qSeg,body.telegram-shot #wSeg{display:none}
.view[hidden]{display:none}
.seg{display:inline-flex;border:1px solid var(--line);border-radius:8px;overflow:hidden;margin-bottom:10px}
.seg button{border:0;background:var(--card);color:var(--sub);font:inherit;padding:6px 14px;cursor:pointer}
.seg button+button{border-left:1px solid var(--line)}
.seg button.on{background:var(--ink);color:var(--bg);font-weight:600}
.cm-head{display:flex;justify-content:space-between;align-items:baseline;gap:8px;margin:4px 0 10px}
.cm-head h2{font-size:17px;margin:0}
.cm-head span{color:var(--sub);font-size:13px}
.win{margin-bottom:18px}
.win h3{font-size:14px;margin:0 0 8px;color:var(--sub);font-weight:600}
.cards{display:grid;grid-template-columns:1fr;gap:10px}
@media (min-width:700px){.cards{grid-template-columns:1fr 1fr}}
@media (min-width:1000px){.cards{grid-template-columns:1fr 1fr 1fr}}
.card{background:var(--card);border:1px solid var(--line);border-radius:10px;padding:12px}
.card .top{display:flex;justify-content:space-between;align-items:baseline;gap:8px;margin-bottom:8px}
.card .top b{font-size:15px}
.kind{font-size:12.5px;white-space:nowrap}
.kind.conflict{color:var(--na)} .kind.up{color:var(--up)} .kind.dn{color:var(--dn)}
.per{background:var(--soft);border-radius:7px;padding:7px 10px;margin-top:6px;display:flex;justify-content:space-between;gap:8px;align-items:baseline}
.per .e{color:var(--sub);font-size:12.5px}
.per .v{font-weight:700;white-space:nowrap}
.per .v.u{color:var(--up)} .per .v.d{color:var(--dn)} .per .v.f,.per .v.na{color:var(--flat);font-weight:400}
.note{color:var(--sub);font-size:12.5px;margin-top:10px}
details.basis{margin-top:20px;background:var(--card);border:1px solid var(--line);border-radius:10px;padding:10px 12px;color:var(--sub);font-size:13px}
details.basis summary{cursor:pointer;color:var(--ink);font-weight:600}
details.basis ul{margin:8px 0 0;padding-left:18px}
.footer{margin-top:14px;text-align:right;font-size:12px;color:var(--sub)}
.footer a{color:var(--accent);text-decoration:none}

/* 텔레그램 공유용 스크린샷 모드 (?telegram=1&fund=kq): 비중 변화 + 수량 변화를 한 장에 */
body.telegram-shot{background:#fff}
body.telegram-shot .wrap{width:1080px;max-width:none;padding:28px 32px 30px}
body.telegram-shot #etfs,body.telegram-shot #tabs,body.telegram-shot details.basis{display:none}
body.telegram-shot .cols{grid-template-columns:1fr 1fr}
body.telegram-shot #v-q[hidden]{display:block}
body.telegram-shot #v-q{margin-top:16px}
</style>"""

HTML_JS_FUNCS = r"""<script>
var state = {etf: DATA[0].id, tab: "w", topAll: false, qSort: "rs", histDays: 3, histMetric: "q", wOnly: false};
var capOn = true;  // 시총 자료가 있는 화면인지. 없으면 강도 정렬·시총 표시를 감춘다.
var params = new URLSearchParams(window.location.search);
var telegram = params.get("telegram") === "1";

function md(d){ var p = d.split("-"); return +p[1] + "/" + +p[2]; }
function digits(r){ return r.d !== 0 && Math.abs(r.d) < 0.005 ? 4 : 2; }
function fw(v, n){ return v === 0 ? "0" : v.toFixed(n); }
function fq(v){ return Math.abs(v).toLocaleString("ko-KR"); }
function sq(v){ return (v > 0 ? "+" : v < 0 ? "−" : "") + fq(v); }
function esc(s){ return String(s).replace(/[&<>"]/g, function(c){ return {"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;"}[c]; }); }
function cur(){ return DATA.filter(function(x){ return x.id === state.etf; })[0]; }

function qtyChip(r){
  if (r.dq === null) return '<span class="chip na">수량 확인 불가</span>';
  if (r.new) return '<span class="chip u">신규 편입 · 수량 +' + fq(r.qc) + '주</span>';
  if (r.gone) return '<span class="chip d">전량 제외 · 수량 −' + fq(r.qp) + '주</span>';
  if (r.dq > 0) return '<span class="chip u">수량 +' + fq(r.dq) + '주</span>';
  if (r.dq < 0) return '<span class="chip d">수량 −' + fq(r.dq) + '주</span>';
  return '<span class="chip f">수량 동일</span>';
}

function bar(cur_, prev_, axis, showPrev){
  return '<div class="track"><div class="fill" style="width:' + (cur_ / axis * 100) + '%"></div>' +
    (showPrev ? '<div class="tick" style="left:' + (prev_ / axis * 100) + '%"></div>' : '') + '</div>';
}

function badge(r){
  return r.new ? '<span class="badge new">신규</span>' : r.gone ? '<span class="badge gone">제외</span>' : "";
}

function strips(e){
  var rows = e.up.concat(e.dn), html = "";
  var added = rows.filter(function(r){ return r.new; }), gone = rows.filter(function(r){ return r.gone; });
  if (added.length) html += '<div class="strip new"><b>신규 편입 ' + added.length + '</b>' + added.map(function(r){
    return '<span>' + esc(r.n) + ' ' + fw(r.c, digits(r)) + '%</span>'; }).join("") + '</div>';
  if (gone.length) html += '<div class="strip gone"><b>전량 제외 ' + gone.length + '</b>' + gone.map(function(r){
    return '<span>' + esc(r.n) + ' ' + fw(r.p, digits(r)) + '%</span>'; }).join("") + '</div>';
  return html;
}

function weightRow(r, axis){
  var n = digits(r), sign = r.d > 0 ? "+" : "−";
  var qtxt = r.dq === null ? "" : " · " + fq(r.qp) + "→" + fq(r.qc) + "주";
  if (r.score !== null && r.score !== undefined)
    qtxt += ' · <b class="sc ' + (r.score > 0 ? "u" : "d") + '">강도 ' + fscore(r.score) + '</b>';
  return '<div class="row' + (r.new ? ' is-new' : '') + '">' +
    '<div class="l1"><span class="nm" title="' + esc(r.n) + '">' + badge(r) + esc(r.n) + '</span>' +
    '<span class="dl ' + (r.d > 0 ? "u" : "d") + '">' + sign + Math.abs(r.d).toFixed(n) + '%p</span></div>' +
    bar(r.c, r.p, axis, !r.new) +
    '<div class="l3"><span>' + fw(r.p, n) + '% → ' + fw(r.c, n) + '%' + qtxt + '</span>' + qtyChip(r) + '</div>' +
    '</div>';
}

function fcap(v){ return v >= 10000 ? (v / 10000).toFixed(v >= 100000 ? 0 : 1) + "조" : Math.round(v).toLocaleString("ko-KR") + "억"; }
function fscore(s){ var a = Math.abs(s); return (s > 0 ? "+" : s < 0 ? "−" : "") + (a < 1 ? "<1" : Math.round(a)); }

function qtyRow(r){
  var pct = r.new ? "신규 편입" : r.gone ? "전량 제외" : (r.pct === null ? "" : (r.pct > 0 ? "+" : "−") + Math.abs(r.pct).toFixed(1) + "%");
  var w = r.d === null ? "비중 미산출" : "비중 " + fw(r.p, digits(r)) + "% → " + fw(r.c, digits(r)) + "%";
  var cap = r.cap === null ? (capOn ? " · 시총 미확인" : "") : " · 시총 " + fcap(r.cap);
  var str = r.score === null ? "" :
    '<div class="str" title="시총 대비 강도 (이 ETF 안 최댓값 = 100)"><div class="sfill ' + (r.score > 0 ? "u" : "d") +
    '" style="width:' + Math.max(2, Math.abs(r.score)) + '%"></div></div>';
  return '<div class="row' + (r.new ? ' is-new' : '') + '">' +
    '<div class="l1"><span class="nm" title="' + esc(r.n) + '">' + badge(r) + esc(r.n) + '</span>' +
    '<span class="dl ' + (r.dq > 0 ? "u" : "d") + '">' + sq(r.dq) + '주</span></div>' + str +
    '<div class="l3"><span>' + fq(r.qp) + ' → ' + fq(r.qc) + '주 · ' + w + cap + '</span><span class="rt">' +
    (r.score === null ? "" : '<b class="sc ' + (r.score > 0 ? "u" : "d") + '">강도 ' + fscore(r.score) + '</b> · ') + pct + '</span></div>' +
    '</div>';
}

function sortQty(rows, up){
  if (state.qSort !== "rs" || !capOn) return rows;
  return rows.slice().sort(function(a, b){
    if (a.score === null || b.score === null) return (a.score === null) - (b.score === null);
    return up ? b.score - a.score : a.score - b.score;
  });
}

function renderWeight(e){
  document.getElementById("strips").innerHTML = strips(e);
  document.getElementById("legend").innerHTML =
    '<span><i class="lg-bar"></i>현재 비중</span><span><i class="lg-tick"></i>이전 비중</span>' +
    '<span>막대 축 0 ~ ' + e.axis.toFixed(2) + '% (두 패널 공통)</span>';
  // 수량이 그대로인 종목은 주가 변동만으로 비중이 바뀐 것이라 필터로 걸러 볼 수 있게 한다.
  var only = state.wOnly && !telegram && e.hasQty, hidden = 0;
  document.getElementById("wSeg").hidden = !e.hasQty;
  document.querySelectorAll("#wSeg button").forEach(function(b){ b.classList.toggle("on", (b.dataset.w === "q") === only); });
  ["up", "dn"].forEach(function(k){
    var rows = only ? e[k].filter(function(r){ return r.dq !== null && r.dq !== 0; }) : e[k];
    hidden += e[k].length - rows.length;
    document.getElementById(k).innerHTML = rows.length
      ? rows.map(function(r){ return weightRow(r, e.axis); }).join("")
      : '<div class="empty">' + (only ? "수량이 바뀐 종목 없음" : "해당 종목 없음") + '</div>';
    document.getElementById(k === "up" ? "nUp" : "nDn").textContent =
      (only ? rows.length + " / " : "") + e[k].length + "종목";
  });
  var extra = (only ? "수량이 그대로인 " + hidden + "종목 숨김 · " : "") + "비중 변화 없음 " + e.same + "종목";
  if (e.unknownW.length) extra += " · 비중 미산출 " + e.unknownW.length + "종목: " +
    e.unknownW.map(function(r){ return esc(r.n) + " (" + (r.dq === null ? "수량 확인 불가" : "수량 " + sq(r.dq) + "주") + ")"; }).join(", ");
  document.getElementById("extra").innerHTML = extra;
}

function renderQty(e){
  capOn = !!e.capCount;
  document.getElementById("qSeg").hidden = !capOn;
  document.querySelectorAll("#qSeg button").forEach(function(b){ b.classList.toggle("on", b.dataset.s === state.qSort); });
  [["qUp", "qup", "nQUp"], ["qDn", "qdn", "nQDn"]].forEach(function(a){
    var rows = sortQty(e[a[0]], a[0] === "qUp");
    document.getElementById(a[1]).innerHTML = rows.length
      ? rows.map(qtyRow).join("")
      : '<div class="empty">' + (e.hasQty ? "보고서에 해당 수량 변화 없음" : "이 ETF 자료에 수량이 없음") + '</div>';
    document.getElementById(a[2]).textContent = rows.length + "종목";
  });
  var t = "수량 동일 " + e.qSame + "종목";
  if (e.qUnknown.length) t += " · 수량 확인 불가 " + e.qUnknown.length + "종목: " + e.qUnknown.map(esc).join(", ");
  t += state.qSort === "rs" && capOn
    ? " · 정렬: 시총 대비 강도 순(시총 미확인은 뒤로)"
    : " · 정렬: 증감률 순(신규 편입·전량 제외 먼저)";
  if (e.capDates && e.capDates.length) t += " · 시총 기준일 " + e.capDates.map(md).join(", ");
  document.getElementById("qextra").innerHTML = t;
}

function renderHistory(e){
  var h = e.history[String(state.histDays)], metric = state.histMetric;
  document.querySelectorAll("#histPeriods button").forEach(function(b){
    b.classList.toggle("on", +b.dataset.days === state.histDays);
  });
  document.querySelectorAll("#histMetrics button").forEach(function(b){
    b.classList.toggle("on", b.dataset.metric === metric);
  });
  document.getElementById("histDates").textContent = h.prev
    ? md(h.prev) + " → " + md(h.curr) + " · " + state.histDays + "거래일 순변화"
    : md(h.curr) + " 기준";
  document.getElementById("histStatus").textContent = h.available ? "" : h.message;
  document.getElementById("histStatus").hidden = h.available;
  document.getElementById("histContent").hidden = !h.available;
  if (!h.available) return;
  var v = h.view, quantity = metric === "q";
  capOn = !!v.capCount;
  document.getElementById("histStrips").innerHTML = strips(v);
  document.getElementById("histLegend").innerHTML = quantity
    ? "수량 증감률순 · 신규 편입 먼저 · 1CU 기준"
    : '<span><i class="lg-bar"></i>현재 비중</span><span><i class="lg-tick"></i>기간 시작 비중</span>' +
      '<span>막대 축 0 ~ ' + v.axis.toFixed(2) + '% (두 패널 공통)</span>';
  ["up", "dn"].forEach(function(k){
    var rows = quantity ? v[k === "up" ? "qUp" : "qDn"] : v[k];
    document.getElementById(k === "up" ? "histUpTitle" : "histDnTitle").textContent =
      (quantity ? "수량 " : "비중 ") + (k === "up" ? "증가" : "감소");
    document.getElementById(k === "up" ? "histNUp" : "histNDn").textContent = rows.length + "종목";
    document.getElementById(k === "up" ? "histUp" : "histDn").innerHTML = rows.length
      ? rows.map(function(r){ return quantity ? qtyRow(r) : weightRow(r, v.axis); }).join("")
      : '<div class="empty">' + (quantity && !v.hasQty ? "전후 자료의 수량 확인 불가" : "해당 종목 없음") + '</div>';
  });
  var t = quantity ? (v.hasQty ? "수량 동일 " + v.qSame + "종목" : "전후 자료의 수량 확인 불가")
    : "비중 동일 " + v.same + "종목";
  var unknown = quantity ? v.qUnknown : v.unknownW.map(function(r){ return r.n; });
  if (unknown.length) t += " · " + (quantity ? "수량 확인 불가 " : "비중 미산출 ") +
    unknown.length + "종목: " + unknown.join(", ");
  t += " · 비중 합계(현금 포함): 시작 " + v.psum + "% → 현재 " + v.csum + "%";
  if (quantity && v.capDates.length) t += " · 시총 기준일 " + v.capDates.map(md).join(", ");
  document.getElementById("histExtra").textContent = t;
}

function renderTop(e){
  var axis = e.top.length ? e.top[0].w : 1, all = state.topAll;
  var list = all ? e.top : e.top.slice(0, 10);
  document.querySelectorAll("#topSeg button").forEach(function(b){ b.classList.toggle("on", (b.dataset.n === "all") === all); });
  document.getElementById("topAllBtn").textContent = "전체 " + e.top.length + "종목";
  document.getElementById("topTitle").textContent = md(e.curr) + (all ? " 보유 전체 " + e.top.length + "종목" : " 보유 상위 10종목");
  document.getElementById("top").innerHTML = list.map(function(t, i){
    return '<div class="row"><div class="l1"><span class="nm"><span class="rk">' + (i + 1) + '</span>' + esc(t.n) +
      '</span><span class="dl">' + t.w.toFixed(2) + '%</span></div>' + bar(t.w, 0, axis, false) +
      (t.q === null ? "" : '<div class="l3"><span>1CU ' + fq(t.q) + '주</span><span></span></div>') + '</div>';
  }).join("");
}

function renderCommon(){
  var label = {conflict: "방향 충돌", up: "공통 수량 증가", dn: "공통 수량 감소"};
  document.getElementById("common").innerHTML = COMMON.length ? COMMON.map(function(w){
    var body = w.items.length ? '<div class="cards">' + w.items.map(function(it){
      return '<div class="card"><div class="top"><b>' + esc(it.n) + '</b><span class="kind ' + it.kind + '">' +
        label[it.kind] + '</span></div>' + it.per.map(function(p){
          var cls = p.dq === null ? "na" : p.dq > 0 ? "u" : p.dq < 0 ? "d" : "f";
          var txt = p.dq === null ? "수량 확인 불가" : p.dq === 0 ? "수량 동일" : "수량 " + sq(p.dq) + "주";
          return '<div class="per"><span class="e">' + esc(p.etf) + '</span><span class="v ' + cls + '">' + txt + '</span></div>';
        }).join("") + '</div>';
    }).join("") + '</div>' : '<div class="empty">두 ETF 이상에서 함께 수량이 바뀐 종목 없음</div>';
    return '<div class="win"><h3>' + md(w.prev) + ' → ' + md(w.curr) + ' · ' + w.etfs.map(esc).join(", ") +
      (w.byName ? ' · 일부 종목은 종목명으로 연결' : '') + '</h3>' + body + '</div>';
  }).join("") : '<div class="empty">비교 구간이 같은 ETF가 두 개 이상 없음</div>';
}

function render(){
  var e = cur(), common = state.tab === "common";
  document.querySelectorAll("#etfs button").forEach(function(b){ b.classList.toggle("on", b.dataset.id === state.etf); });
  document.getElementById("etfs").classList.toggle("dim", common);
  document.querySelectorAll("#tabs button[data-tab]").forEach(function(b){ b.classList.toggle("on", b.dataset.tab === state.tab); });
  var activeTab = document.querySelector("#tabs button.on"), tabs = document.getElementById("tabs");
  if (activeTab) {
    var br = activeTab.getBoundingClientRect(), nr = tabs.getBoundingClientRect();
    if (br.right > nr.right) tabs.scrollLeft += br.right - nr.right;
    else if (br.left < nr.left) tabs.scrollLeft -= nr.left - br.left;
  }
  document.querySelectorAll(".view").forEach(function(v){ v.hidden = v.id !== "v-" + state.tab; });
  document.getElementById("sel").innerHTML = common
    ? '<span class="span">모든 ETF · 비교 구간별로 나눠 표시</span>'
    : '<b>' + esc(e.name) + '</b><span class="span">' + md(e.prev) + ' → ' + md(e.curr) + ' 비교</span>';
  if (state.tab === "w") renderWeight(e);
  if (state.tab === "q" || telegram) renderQty(e);
  if (state.tab === "top") renderTop(e);
  if (common) renderCommon();
  if (state.tab === "history") {
    var h = e.history[String(state.histDays)];
    document.getElementById("sel").innerHTML = '<b>' + esc(e.name) + '</b><span class="span">' +
      state.histDays + '거래일 비교 · ' + (h.prev ? esc(md(h.prev)) + ' → ' : '') + esc(md(h.curr)) + '</span>';
    renderHistory(e);
  }
  document.getElementById("sums").textContent = e.name + " 비중 합계(현금 포함): " + md(e.prev) + " " + e.psum + "% (" + e.nPrev +
    "종목), " + md(e.curr) + " " + e.csum + "% (" + e.nCurr + "종목)";
  if (!telegram) { try { localStorage.setItem("etf-view", JSON.stringify(state)); } catch (err) {} }
}

// 다른 ETF보다 자료 날짜가 늦은 ETF는 버튼에 그 날짜를 붙여 한눈에 구분한다.
var latestCurr = DATA.map(function(e){ return e.curr; }).sort().pop();
document.getElementById("etfs").innerHTML = DATA.map(function(e){
  return '<button data-id="' + e.id + '">' + esc(e.short) +
    (e.curr < latestCurr ? ' <span class="lag" title="다른 ETF보다 이전 날짜 자료">' + md(e.curr) + ' 자료</span>' : '') + '</button>';
}).join("") + MISSING.map(function(n){
  return '<button disabled title="이번 실행에서 자료를 받지 못했습니다">' + esc(n) + ' <span class="lag">자료 없음</span></button>';
}).join("");
document.getElementById("wSeg").addEventListener("click", function(ev){
  var b = ev.target.closest("button"); if (!b) return;
  state.wOnly = b.dataset.w === "q"; render();
});
document.getElementById("etfs").addEventListener("click", function(ev){
  var b = ev.target.closest("button"); if (!b) return;
  state.etf = b.dataset.id; if (state.tab === "common") state.tab = "w"; render();
});
document.getElementById("topSeg").addEventListener("click", function(ev){
  var b = ev.target.closest("button"); if (!b) return;
  state.topAll = b.dataset.n === "all"; render();
});
document.getElementById("qSeg").addEventListener("click", function(ev){
  var b = ev.target.closest("button"); if (!b) return;
  state.qSort = b.dataset.s; render();
});
document.getElementById("tabs").addEventListener("click", function(ev){
  var b = ev.target.closest("button[data-tab]"); if (!b) return;
  state.tab = b.dataset.tab; render();
});
document.getElementById("histPeriods").addEventListener("click", function(ev){
  var b = ev.target.closest("button[data-days]"); if (!b) return;
  state.histDays = +b.dataset.days; render();
});
document.getElementById("histMetrics").addEventListener("click", function(ev){
  var b = ev.target.closest("button[data-metric]"); if (!b) return;
  state.histMetric = b.dataset.metric; render();
});
if (telegram) {
  document.documentElement.setAttribute("data-theme", "light");
  document.body.classList.add("telegram-shot");
} else {
  try {
    var s = JSON.parse(localStorage.getItem("etf-view") || "null");
    if (s && DATA.some(function(e){ return e.id === s.etf; })) state.etf = s.etf;
    if (s && ["w", "q", "top", "common", "history"].indexOf(s.tab) >= 0) state.tab = s.tab;
    if (s && s.topAll === true) state.topAll = true;
    if (s && s.wOnly === true) state.wOnly = true;
    if (s && (s.qSort === "rs" || s.qSort === "pct")) state.qSort = s.qSort;
    if (s && [3, 5, 10].indexOf(s.histDays) >= 0) state.histDays = s.histDays;
    if (s && ["w", "q"].indexOf(s.histMetric) >= 0) state.histMetric = s.histMetric;
  } catch (err) {}
}
var fundParam = params.get("fund");
if (fundParam && DATA.some(function(e){ return e.id === fundParam; })) state.etf = fundParam;
if (telegram) state.tab = "w";
render();
</script>"""

HTML_BODY = """<div class="wrap">
  <header><h1>ETF 구성 변화</h1><span class="date">__REPORT_DATE__ 보고서</span></header>
  <nav class="etfs" id="etfs"></nav>
  <div class="sel" id="sel"></div>
  <nav class="tabs" id="tabs">
    <button data-tab="w">비중 변화</button>
    <button data-tab="q">수량 변화</button>
    <button data-tab="top">보유 TOP 10</button>
    <button data-tab="common">ETF 공통</button>
    <button data-tab="history">3·5·10일</button>
  </nav>

  <section class="view" id="v-w">
    <div id="strips"></div>
    <div class="seg" id="wSeg"><button data-w="all">전체</button><button data-w="q">수량 바뀐 종목만</button></div>
    <div class="legend" id="legend"></div>
    <div class="cols">
      <section class="panel up"><h2><span>비중 증가</span><span class="cnt" id="nUp"></span></h2><div id="up"></div></section>
      <section class="panel dn"><h2><span>비중 감소</span><span class="cnt" id="nDn"></span></h2><div id="dn"></div></section>
    </div>
    <div class="extra" id="extra"></div>
  </section>

  <section class="view" id="v-q">
    <div class="seg" id="qSeg"><button data-s="rs">시총 대비 강도순</button><button data-s="pct">증감률순</button></div>
    <div class="cols">
      <section class="panel up"><h2><span>수량 증가</span><span class="cnt" id="nQUp"></span></h2><div id="qup"></div></section>
      <section class="panel dn"><h2><span>수량 감소</span><span class="cnt" id="nQDn"></span></h2><div id="qdn"></div></section>
    </div>
    <div class="extra" id="qextra"></div>
  </section>

  <section class="view" id="v-top">
    <div class="seg" id="topSeg"><button data-n="10">TOP 10</button><button data-n="all" id="topAllBtn">전체</button></div>
    <section class="panel"><h2><span id="topTitle"></span><span class="cnt">현재 비중</span></h2><div id="top"></div></section>
  </section>

  <section class="view" id="v-common">
    <div class="cm-head"><h2>ETF 공통 수량 변화</h2><span>동일 비교 구간끼리 집계</span></div>
    <div id="common"></div>
    <div class="note">종목코드로 연결했습니다. ETF마다 1CU 크기가 달라 수량을 합산하지 않습니다. 수량 확인 불가·수량 동일인 ETF는 신호에 넣지 않고 참고로만 표시합니다.</div>
  </section>

  <section class="view" id="v-history">
    <div class="seg" id="histPeriods"><button data-days="3">3거래일</button><button data-days="5">5거래일</button><button data-days="10">10거래일</button></div>
    <div class="seg" id="histMetrics"><button data-metric="q">수량 변화</button><button data-metric="w">비중 변화</button></div>
    <div class="note" id="histDates"></div>
    <div class="empty" id="histStatus" role="status"></div>
    <div id="histContent">
      <div id="histStrips"></div>
      <div class="legend" id="histLegend"></div>
      <div class="cols">
        <section class="panel up"><h2><span id="histUpTitle"></span><span class="cnt" id="histNUp"></span></h2><div id="histUp"></div></section>
        <section class="panel dn"><h2><span id="histDnTitle"></span><span class="cnt" id="histNDn"></span></h2><div id="histDn"></div></section>
      </div>
      <div class="extra" id="histExtra"></div>
    </div>
    <div class="note">각 ETF의 표시 기준일에서 3·5·10거래일 전 구성과 비교한 순변화(종료 − 시작)입니다. 매일의 매수·매도 합계나 연속 매수 신호가 아닙니다. 날짜별 저장 자료를 사용하며 필요한 날짜가 없으면 미산출로 표시합니다. 수량은 1CU 기준이므로 CU 단위 변경의 영향도 포함될 수 있습니다.</div>
  </section>

  <details class="basis">
    <summary>계산 기준·자료 범위</summary>
    <ul>
      <li>각 ETF가 공시한 1CU 구성 종목(PDF)의 두 날짜를 종목코드로 비교했습니다. 실제 체결 내역이 아닙니다.</li>
      <li>비중 증가는 매수, 비중 감소는 매도를 뜻하지 않습니다. 주가 변동만으로도 비중이 바뀝니다. 수량 상태는 비중과 별도로 판정합니다.</li>
      <li>전후 수량 중 하나라도 확인되지 않으면 <b>수량 확인 불가</b>로 표시하고 0으로 채우지 않습니다.</li>
      <li>그날 목록의 비중 합계가 __FULL_MIN__% 이상일 때만 전체 목록으로 보고, 목록에 없는 종목을 0(신규 편입·전량 제외)으로 봅니다. 그 미만이면 비중·수량을 미산출로 둡니다.</li>
      <li><b>시총 대비 강도</b>: 1CU 수량 변화 ÷ 상장주식수(시가총액 ÷ 같은 날 종가)를 이 ETF 안에서 가장 큰 값 = 100으로 환산했습니다. 같은 수량을 사도 시총 1조 종목보다 1천억 종목에 주는 영향이 크다는 뜻입니다. ETF마다 1CU 크기가 달라 ETF끼리는 비교하지 않습니다. 시총은 kiwoom-flow-radar 저장 자료에서 비교 종료일 이하 가장 최근 날짜를 씁니다.</li>
      <li>날짜는 모든 ETF에서 <b>PDF 적용일</b> 기준입니다. 적용일 자료에는 전 영업일 종가 기준 보유 내역이 담깁니다. 보유 기준일로 공시하는 DS는 다음 영업일로 바꿔 맞췄습니다.</li>
      <li>현금은 종목 비교에서 제외했습니다. 당일 자료가 아직 올라오지 않은 ETF는 하루 전 자료로 비교하고 버튼에 그 날짜를 표시합니다.</li>
      <li>3·5·10일은 주말·한국 공휴일·근로자의 날·연말 휴장일을 제외해 계산합니다. 거래소의 별도 임시 휴장일은 달력에 반영되지 않을 수 있으므로 표시된 시작·종료 날짜를 확인하세요.</li>
      <li id="sums"></li>
    </ul>
  </details>
  <div class="footer">출처 : 빠르고 정확한 주식정보방 &nbsp;<a href="https://t.me/fastest_info1" target="_blank">t.me/fastest_info1</a></div>
</div>"""

HTML_ORDER = ["timefolio_kosdaq", "timefolio_kospi", "koact_kosdaq", "tiger_kosdaq_active", "funetf_ds_kosdaq"]


def _qty_names_text(res: dict, up: bool, limit: int = 10,
                    html: bool = True) -> Tuple[int, str]:
    """수량 증가/감소 종목을 비중 변화폭 순으로 '종목명(+N주)' 형태로 표시한다."""
    items = [x for x in res.get("qty_chg", []) if (x["dq"] > 0 if up else x["dq"] < 0)]
    items.sort(key=lambda x: abs(x.get("d") or 0), reverse=True)
    fmt = escape if html else str
    parts = [f"{fmt(str(x['n']))}({x['dq']:+,}주)" for x in items[:limit]]
    if len(items) > limit:
        parts.append(f"외 {len(items) - limit}종목")
    return len(items), (" · ".join(parts) if parts else "없음")


def _build_common_data(results: dict) -> list:
    """비교 시작·종료일이 같은 ETF끼리만 묶어 공통 수량 변화를 찾는다.

    ETF마다 1CU 크기가 달라 수량은 합산하지 않고 ETF별로 나란히 보여준다.
    수량 확인 불가(None)·수량 동일(0)은 신호로 세지 않는다.
    """
    windows: dict = {}
    for key in HTML_ORDER:
        if key in results:
            res = results[key]
            windows.setdefault((res["_prev_d"], res["_curr_d"]), []).append(key)

    common = []
    for (prev_d, curr_d), keys in sorted(windows.items(), reverse=True):
        if len(keys) < 2:
            continue
        views = [(ETFS[k]["short_label"], results[k]["view"]) for k in keys]
        items = []
        for sk in set().union(*(v["qtyByKey"] for _, v in views)):
            per = [{"etf": label, "dq": v["qtyByKey"][sk]} for label, v in views if sk in v["qtyByKey"]]
            moved = [p for p in per if p["dq"] not in (None, 0)]
            if len(moved) < 2:
                continue
            signs = {p["dq"] > 0 for p in moved}
            kind = "conflict" if len(signs) == 2 else ("up" if True in signs else "dn")
            name = next(v["nameByKey"][sk] for _, v in views if sk in v["nameByKey"])
            items.append({"n": name, "kind": kind, "per": per, "nEtf": len(moved)})
        order = {"conflict": 0, "up": 1, "dn": 2}
        items.sort(key=lambda x: (order[x["kind"]], -x["nEtf"], x["n"]))
        common.append({
            "prev": prev_d.isoformat(), "curr": curr_d.isoformat(),
            "etfs": [label for label, _ in views],
            "byName": any(v["byName"] for _, v in views),
            "items": items,
        })
    return common


def _json_for_script(data) -> str:
    return json.dumps(data, ensure_ascii=False).replace("</", "<\\/")


def _load_market_caps(codes: set, on_or_before: date) -> dict:
    """종목별로 기준일 이하 가장 최근 날짜의 시가총액(억원)과 같은 날짜 종가를 읽는다."""
    if not codes or not RADAR_DB.exists():
        if codes:
            log.warning(f"  시총 DB 없음({RADAR_DB}) → 시총 대비 강도 미산출")
        return {}
    import sqlite3
    out = {}
    try:
        con = sqlite3.connect(f"file:{RADAR_DB}?mode=ro", uri=True)
        try:
            for code in codes:
                row = con.execute(
                    "SELECT c.date, c.market_cap_eok, d.close FROM caps c "
                    "JOIN daily d ON d.date = c.date AND d.code = c.code "
                    "WHERE c.code = ? AND c.date <= ? AND c.market_cap_eok > 0 AND d.close > 0 "
                    "ORDER BY c.date DESC LIMIT 1",
                    (code, on_or_before.isoformat()),
                ).fetchone()
                if row:
                    out[code] = {"date": row[0], "cap": float(row[1]), "close": float(row[2])}
        finally:
            con.close()
    except sqlite3.Error as e:
        log.warning(f"  시총 DB 읽기 실패: {e} → 시총 대비 강도 미산출")
        return {}
    return out


def _attach_cap_strength(view: dict, curr_d: date) -> None:
    """시총 대비 강도: 1CU 수량 변화 ÷ 상장주식수(시총÷종가)를 ETF 안 최댓값 = 100으로 환산.

    1조 종목과 1천억 종목에 같은 금액이 들어가도 의미가 다르므로 종목 크기로 나눈다.
    1CU 크기는 ETF마다 달라 점수는 같은 ETF 안에서만 비교한다.
    """
    rows = {id(r): r for k in ("up", "dn", "unknownW", "qUp", "qDn") for r in view[k]}.values()
    codes = {r["k"][2:] for r in rows if r["k"].startswith("C:")}
    caps = _load_market_caps(codes, curr_d)
    for r in rows:
        info = caps.get(r["k"][2:]) if r["k"].startswith("C:") else None
        r["cap"] = round(info["cap"]) if info else None
        r["capDate"] = info["date"] if info else None
        shares = info["cap"] * 1e8 / info["close"] if info else None
        r["rs"] = r["dq"] / shares if shares and r["dq"] else None
    top = max((abs(r["rs"]) for r in rows if r["rs"]), default=0)
    for r in rows:
        # 소수 1자리로 남겨 1 미만의 작은 강도도 방향이 보이게 한다(화면에서 <1로 표시)
        r["score"] = round(r["rs"] / top * 100, 1) if r["rs"] and top else None
    view["capCount"] = sum(1 for r in rows if r["cap"] is not None)
    view["capDates"] = sorted({r["capDate"] for r in rows if r["capDate"]})


def _history_start_date(curr_d: date, days: int) -> date:
    """자료 개수 대신 거래일 간격을 센다. 누락된 CSV 때문에 기간을 늘리지 않는다."""
    if KR_HOLIDAYS is None:
        raise ValueError("한국 공휴일 달력(holidays)이 없어 거래일을 계산할 수 없습니다")
    result, remaining = curr_d, days
    while remaining:
        result -= timedelta(days=1)
        if is_business_day(result):
            remaining -= 1
    return result


def _load_history_snapshot(key: str, d: date) -> pd.DataFrame:
    """전체 날짜별 CSV만 읽는다. 요약 TXT·HTML은 누락 종목이 있어 입력으로 쓰지 않는다."""
    path = NORM / f"{key}_{d.isoformat()}.csv"
    if not path.exists():
        raise ValueError(f"{d.isoformat()} 구성종목 저장 자료가 없습니다")
    df = pd.read_csv(path, encoding="utf-8-sig", dtype={"code": "string"})
    if not {"name", "weight"}.issubset(df.columns) or df.empty:
        raise ValueError(f"{d.isoformat()} 구성종목 자료가 비어 있거나 필수 열이 없습니다")
    df = df.copy()
    if df["name"].isna().any() or df["name"].astype(str).str.strip().eq("").any():
        raise ValueError(f"{d.isoformat()} 구성종목 자료에 종목명이 없습니다")
    if "code" not in df:
        df["code"] = pd.NA
    df["code"] = df["code"].map(clean_code)
    df["weight"] = pd.to_numeric(df["weight"], errors="coerce")
    if not df["weight"].between(0, 100).all() or df["weight"].sum() <= 0:
        raise ValueError(f"{d.isoformat()} 비중 자료가 유효하지 않습니다")
    if "quantity" not in df:
        df["quantity"] = float("nan")
    df["quantity"] = pd.to_numeric(df["quantity"], errors="coerce")
    df.loc[~df["quantity"].between(0, float("inf"), inclusive="left"), "quantity"] = float("nan")
    if _make_match_key(df).duplicated().any():
        raise ValueError(f"{d.isoformat()} 구성종목 자료에 중복 종목이 있습니다")
    return df


def _build_history_data(key: str, curr_d: date,
                        curr_df: Optional[pd.DataFrame] = None) -> dict:
    history = {}
    current, current_error = curr_df, None
    if current is None:
        try:
            current = _load_history_snapshot(key, curr_d)
        except (OSError, ValueError, UnicodeError, pd.errors.ParserError) as exc:
            current_error = str(exc)
    for days in (3, 5, 10):
        entry = {"prev": None, "curr": curr_d.isoformat(), "available": False}
        try:
            start = _history_start_date(curr_d, days)
            entry["prev"] = start.isoformat()
            if current_error:
                raise ValueError(current_error)
            previous = _load_history_snapshot(key, start)
            full, *_, has_qty = compare(previous, current)
            view = _build_view_data(full, current, has_qty)
            _attach_cap_strength(view, curr_d)
            entry.update(available=True, view=view)
        except (OSError, ValueError, UnicodeError, pd.errors.ParserError) as exc:
            entry["message"] = f"{days}거래일 비교 미산출: {exc}"
            log.warning(f"  [{key}] {entry['message']}")
        history[str(days)] = entry
    return history


def generate_html_report(results: dict, prev_d: date, curr_d: date) -> Path:
    """results: {key: html_data_dict} — KEY는 ETFS의 키와 동일"""
    # 실패한 ETF를 빈 데이터로 채우지 않는다. 그래야 PNG도 성공한 ETF만 생성된다.
    data = []
    for key in HTML_ORDER:
        if key not in results:
            log.warning(f"  HTML: {key} 결과 없음 → 해당 ETF 버튼 생략")
            continue
        res, info = results[key], ETFS[key]
        etf_prev_d = res.get("_prev_d") or prev_d
        etf_curr_d = res.get("_curr_d") or curr_d
        _attach_cap_strength(res["view"], etf_curr_d)
        view = {k: v for k, v in res["view"].items() if k not in ("qtyByKey", "nameByKey")}
        data.append({"id": info["html_id"], "short": info["short_label"], "name": info["name"],
                     "prev": etf_prev_d.isoformat(), "curr": etf_curr_d.isoformat(), **view,
                     "history": _build_history_data(key, etf_curr_d, res.get("_curr_df"))})

    body = (HTML_BODY.replace("__REPORT_DATE__", curr_d.strftime("%Y.%m.%d"))
                     .replace("__FULL_MIN__", f"{FULL_LIST_MIN_WEIGHT:g}"))
    html = f"""<!DOCTYPE html>
<html lang="ko">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>ETF 구성 변화 {curr_d.strftime('%Y.%m.%d')}</title>
{HTML_CSS}
</head>
<body>
{body}
<script>
var DATA = {_json_for_script(data)};
var COMMON = {_json_for_script(_build_common_data(results))};
var MISSING = {_json_for_script([ETFS[k]["short_label"] for k in HTML_ORDER if k not in results])};
</script>
{HTML_JS_FUNCS}
</body>
</html>"""

    out_path = REPORTS / f"타임_KoAct_TIGER_DS_{prev_d.strftime('%m%d')}_{curr_d.strftime('%m%d')}.html"
    out_path.write_text(html, encoding="utf-8")
    # 정적 호스팅에 폴더째 올릴 수 있는 고정 파일명. 내용은 날짜별 HTML과 동일하다.
    (MOBILE_SITE / "index.html").write_text(html, encoding="utf-8")
    return out_path


# ══════════════════════════════════════════════════════════════════════════
# 텔레그램 공유용 PNG 생성
# ══════════════════════════════════════════════════════════════════════════

def _find_headless_browser() -> Optional[str]:
    """Windows에 기본 설치된 Edge/Chrome 또는 PATH의 Chromium을 찾는다."""
    env_candidates = [
        os.environ.get("EDGE_PATH"),
        os.environ.get("CHROME_PATH"),
    ]
    path_candidates = [
        shutil.which("msedge"),
        shutil.which("msedge.exe"),
        shutil.which("chrome"),
        shutil.which("chrome.exe"),
        shutil.which("chromium"),
        shutil.which("chromium-browser"),
    ]

    pf = os.environ.get("PROGRAMFILES", r"C:\Program Files")
    pfx86 = os.environ.get("PROGRAMFILES(X86)", r"C:\Program Files (x86)")
    local = os.environ.get("LOCALAPPDATA", "")
    windows_candidates = [
        os.path.join(pfx86, "Microsoft", "Edge", "Application", "msedge.exe"),
        os.path.join(pf, "Microsoft", "Edge", "Application", "msedge.exe"),
        os.path.join(pf, "Google", "Chrome", "Application", "chrome.exe"),
        os.path.join(pfx86, "Google", "Chrome", "Application", "chrome.exe"),
        os.path.join(local, "Google", "Chrome", "Application", "chrome.exe") if local else None,
    ]

    for candidate in env_candidates + path_candidates + windows_candidates:
        if candidate and Path(candidate).exists():
            return str(Path(candidate))
    return None


def _estimate_telegram_height(res: dict) -> int:
    """두 열 배치(비중 증가|감소, 수량 증가|감소)에서 모든 행이 보이도록 높이를 계산한다."""
    view = res.get("view", {})
    w_rows = max(len(view.get("up", [])), len(view.get("dn", [])), 1)
    q_rows = max(len(view.get("qUp", [])), len(view.get("qDn", [])), 1)
    # 10/22 실측: 행당 약 70~74px(칩 줄바꿈 시 증가) → 76px로 잡아 잘림 없이 약간의 여백을 둔다
    changed = view.get("up", []) + view.get("dn", [])
    strip_h = sum(60 for flag in ("new", "gone") if any(r.get(flag) for r in changed))
    return max(900, min(16000, 330 + strip_h + w_rows * 76 + 180 + q_rows * 54 + 150))


def _estimate_all_etf_height(results: dict) -> int:
    """네 ETF 차트를 세로로 연결한 단일 PNG의 전체 높이를 계산한다."""
    height = 220
    for res in results.values():
        rows = len(res.get("up", [])) + len(res.get("dn", []))
        name_count = rows + len(res.get("added", [])) + len(res.get("removed", []))
        summary_lines = max(3, (name_count + 7) // 8)
        qty_rows = len(res.get("qty_chg", []))
        height += 500 + rows * 59 + summary_lines * 25 + 2 * 25 + 140 + qty_rows * 72
    return max(1800, min(16000, height))


def _estimate_overview_height(results: dict) -> int:
    """전체 ETF의 변화 종목을 요약한 PNG 높이를 계산한다."""
    height = 190
    for res in results.values():
        up_lines = max(1, (len(res.get("up", [])) + 6) // 7)
        dn_lines = max(1, (len(res.get("dn", [])) + 6) // 7)
        new_lines = max(
            1,
            (len(res.get("added", [])) + len(res.get("removed", [])) + 6) // 7,
        )
        height += 125 + (up_lines + dn_lines + new_lines + 2) * 19
    return max(900, min(1800, height))


def _render_overview_png(results: dict, prev_d: date, curr_d: date,
                         out: Path) -> bool:
    """브라우저에 의존하지 않고 전체 ETF 요약 PNG를 직접 만든다."""
    try:
        from PIL import Image, ImageDraw, ImageFont
    except ImportError:
        log.warning("  전체 ETF PNG 직접 생성 생략: Pillow 미설치")
        return False

    order = [
        "timefolio_kosdaq",
        "timefolio_kospi",
        "koact_kosdaq",
        "tiger_kosdaq_active",
        "funetf_ds_kosdaq",
    ]
    funds = [(key, results[key]) for key in order if key in results]

    def font(size: int, bold: bool = False):
        names = ["malgunbd.ttf" if bold else "malgun.ttf", "arialbd.ttf" if bold else "arial.ttf"]
        for name in names:
            path = Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts" / name
            try:
                return ImageFont.truetype(str(path), size)
            except OSError:
                continue
        return ImageFont.load_default()

    title_font = font(21, True)
    fund_font = font(19, True)
    body_font = font(13)
    label_font = font(13, True)
    small_font = font(12)

    width = 1080
    margin = 32
    card_width = width - margin * 2
    label_width = 115
    names_width = card_width - 34 - label_width
    line_h = 25

    def names_text(items: list, empty: str = "없음") -> str:
        names = [str(x.get("n", "")).strip() for x in items if x.get("n")]
        return " · ".join(names) if names else empty

    def wrap(text: str, max_width: int) -> list[str]:
        parts = text.split(" · ")
        lines: list[str] = []
        current = ""
        for part in parts:
            candidate = part if not current else current + " · " + part
            if current and ImageDraw.Draw(Image.new("RGB", (1, 1))).textlength(candidate, font=body_font) > max_width:
                lines.append(current)
                current = part
            else:
                current = candidate
        if current:
            lines.append(current)
        return lines or ["없음"]

    cards = []
    for key, res in funds:
        added = names_text(res.get("added", []))
        removed = names_text(res.get("removed", []))
        rows = [
            ("비중 증가", names_text(res.get("up", [])), "up"),
            ("비중 감소", names_text(res.get("dn", [])), "down"),
            ("신규 / 제외", f"신규: {added}  |  제외: {removed}", "normal"),
        ]
        for up, word in ((True, "수량 증가"), (False, "수량 감소")):
            n, text = _qty_names_text(res, up, html=False)
            rows.append((f"{word} ({n})", text, "up" if up else "down"))
        wrapped = [(label, wrap(text, names_width), tone) for label, text, tone in rows]
        card_h = 75 + sum(max(line_h, len(lines) * line_h) for _, lines, _ in wrapped) + 18
        cards.append((key, res, wrapped, card_h))

    height = 92 + sum(card[3] for card in cards) + max(0, len(cards) - 1) * 13 + 58
    image = Image.new("RGB", (width, height), "white")
    draw = ImageDraw.Draw(image)

    navy = "#082757"
    muted = "#73849B"
    border = "#C9D8EC"
    rule = "#DCE6F2"
    green = "#147A36"
    red = "#C33232"
    text_color = "#16365C"

    # 제목 왼쪽의 작은 막대 차트 아이콘
    icon_x, icon_y = margin + 4, 37
    draw.rounded_rectangle((icon_x, icon_y, icon_x + 19, icon_y + 19), 3, fill="#E8EEF7")
    draw.rectangle((icon_x + 4, icon_y + 8, icon_x + 7, icon_y + 16), fill="#4D9C78")
    draw.rectangle((icon_x + 9, icon_y + 4, icon_x + 12, icon_y + 16), fill="#5F8FD4")
    draw.rectangle((icon_x + 14, icon_y + 10, icon_x + 17, icon_y + 16), fill="#D95785")
    draw.text((margin + 37, 33), "ETF 구성종목 일일 변화", font=title_font, fill=navy)
    draw.text((width - margin, 36), f"{prev_d:%m/%d} → {curr_d:%m/%d}",
              font=small_font, fill=muted, anchor="ra")
    draw.line((margin, 73, width - margin, 73), fill=navy, width=2)

    y = 91
    for key, res, rows, card_h in cards:
        x1, x2 = margin, width - margin
        draw.rounded_rectangle((x1, y, x2, y + card_h), 13, fill="white", outline=border, width=1)
        pd_, cd_ = res.get("_prev_d"), res.get("_curr_d")
        date_text = f"{pd_:%m/%d} → {cd_:%m/%d}" if pd_ and cd_ else ""
        draw.text((x1 + 17, y + 17), ETFS[key]["html_label"], font=fund_font, fill=navy)
        draw.text((x2 - 17, y + 19), date_text, font=small_font, fill=muted, anchor="ra")
        meta = (f"종목 수 {res.get('n_prev', 0)} → {res.get('n_curr', 0)} · "
                f"신규 {res.get('n_added', 0)} · 제외 {res.get('n_removed', 0)} · "
                f"수량변경 {res.get('n_qty_chg', 0)}")
        draw.text((x1 + 17, y + 48), meta, font=small_font, fill=muted)
        row_y = y + 72
        for label, lines, tone in rows:
            draw.line((x1 + 17, row_y, x2 - 17, row_y), fill=rule, width=1)
            color = green if tone == "up" else red if tone == "down" else navy
            draw.text((x1 + 17, row_y + 6), label, font=label_font, fill=color)
            for idx, line in enumerate(lines):
                draw.text((x1 + 17 + label_width, row_y + 6 + idx * line_h),
                          line, font=body_font, fill=text_color)
            row_y += max(line_h, len(lines) * line_h)
        y += card_h + 13

    footer_y = height - 42
    draw.line((margin, footer_y - 10, width - margin, footer_y - 10), fill=rule, width=1)
    draw.text((width - margin, footer_y), "출처: 빠르고 정확한 주식정보방  t.me/fastest_info1",
              font=small_font, fill=muted, anchor="ra")

    try:
        out.parent.mkdir(parents=True, exist_ok=True)
        image.save(out, "PNG", optimize=True)
        valid = out.exists() and out.stat().st_size >= 1_000
        if valid:
            log.info(f"  전체 ETF PNG 직접 생성: {out.name} ({out.stat().st_size:,} bytes)")
        return valid
    except OSError as e:
        log.warning(f"  전체 ETF PNG 직접 생성 실패({out.name}): {e}")
        return False


def _capture_html_png(browser: str, url: str, out: Path, height: int) -> bool:
    """로컬 HTML 한 화면을 1080px 폭 PNG로 저장한다.

    Edge/Chrome 프로필 잠금, 첫 실행 화면, stale 임시파일, 너무 짧은 렌더링 대기
    때문에 발생하는 간헐적 실패를 줄이고, 실패 시 브라우저 메시지를 로그에 남긴다.
    """
    import tempfile

    out = out.resolve()
    out.parent.mkdir(parents=True, exist_ok=True)

    try:
        if out.exists():
            out.unlink()
    except OSError as e:
        log.warning(f"  기존 임시 PNG 삭제 실패({out.name}): {e}")

    errors: list[str] = []

    with tempfile.TemporaryDirectory(prefix="etf_browser_", ignore_cleanup_errors=True) as profile_dir:
        common = [
            browser,
            "--disable-gpu",
            "--hide-scrollbars",
            "--allow-file-access-from-files",
            "--run-all-compositor-stages-before-draw",
            "--virtual-time-budget=6000",
            "--force-device-scale-factor=1",
            "--no-first-run",
            "--no-default-browser-check",
            "--disable-extensions",
            "--disable-background-networking",
            "--disable-features=msEdgeFirstRunExperience",
            f"--user-data-dir={profile_dir}",
            f"--window-size=1080,{height}",
            f"--screenshot={out}",
            url,
        ]
        if os.name != "nt":
            common.insert(1, "--no-sandbox")

        attempts = [
            [common[0], "--headless=new", *common[1:]],
            [common[0], "--headless", *common[1:]],
        ]

        for attempt_no, cmd in enumerate(attempts, start=1):
            try:
                proc = subprocess.run(
                    cmd,
                    stdout=subprocess.PIPE,
                    stderr=subprocess.PIPE,
                    text=False,
                    timeout=60,
                    check=False,
                )

                size = out.stat().st_size if out.exists() else 0
                is_png = False
                if size >= 1_000:
                    try:
                        is_png = out.read_bytes()[:8] == b"\x89PNG\r\n\x1a\n"
                    except OSError:
                        is_png = False

                if is_png:
                    log.info(
                        f"  PNG 렌더링 성공: {out.name} "
                        f"({size:,} bytes, 시도 {attempt_no})"
                    )
                    return True

                raw = proc.stderr or proc.stdout or b""
                detail = raw.decode("utf-8", errors="replace").strip()
                if len(detail) > 1800:
                    detail = detail[-1800:]
                errors.append(
                    f"시도 {attempt_no}: 종료코드={proc.returncode}, "
                    f"파일크기={size:,} bytes, 메시지={detail or '없음'}"
                )

            except subprocess.TimeoutExpired:
                errors.append(f"시도 {attempt_no}: 브라우저 실행 제한시간 60초 초과")
            except OSError as e:
                errors.append(f"시도 {attempt_no}: 브라우저 실행 오류={e}")

            try:
                if out.exists():
                    out.unlink()
            except OSError:
                pass

    log.warning(f"  PNG 렌더링 실패 상세({out.name}): " + " | ".join(errors))
    return False

def generate_telegram_images(html_path: Path, results: dict,
                             prev_d: date, curr_d: date) -> list[Path]:
    """같은 HTML을 렌더링해 전체 요약 1장과 ETF별 PNG를 만든다.

    한 이미지가 실패해도 나머지 이미지는 계속 생성한다. 성공한 임시파일만
    최종 파일로 교체하므로 이전 정상 결과도 불필요하게 지우지 않는다.
    """
    prev_tag = prev_d.strftime("%m%d")
    curr_tag = curr_d.strftime("%m%d")
    created: list[Path] = []
    failed: list[str] = []

    # 전체 요약은 브라우저 상태와 무관하게 직접 생성한다.
    overview_temp = REPORTS / f"전체ETF_{prev_tag}_{curr_tag}.tmp.png"
    overview_out = REPORTS / f"전체ETF_{prev_tag}_{curr_tag}.png"
    if _render_overview_png(results, prev_d, curr_d, overview_temp):
        try:
            if overview_out.exists():
                overview_out.unlink()
            overview_temp.replace(overview_out)
            created.append(overview_out)
            log.info(f"  ETF별 PNG 생성: {overview_out.name}")
        except OSError as e:
            log.warning(f"  전체 ETF PNG 교체 실패: {e}")
            failed.append("전체ETF")
    else:
        failed.append("전체ETF")

    browser = _find_headless_browser()
    if not browser:
        log.warning(
            "ETF별 PNG 생성 생략: Microsoft Edge/Google Chrome 실행파일을 찾지 못함. "
            "EDGE_PATH 또는 CHROME_PATH 환경변수로 경로를 지정할 수 있습니다."
        )
        return created

    log.info(f"  PNG 렌더링 브라우저: {browser}")

    order = [
        ("timefolio_kosdaq", "kq", "TIME_코스닥"),
        ("timefolio_kospi", "kp", "TIME_코스피"),
        ("koact_kosdaq", "ka", "KoAct_코스닥"),
        ("tiger_kosdaq_active", "tg", "TIGER_코스닥"),
        ("funetf_ds_kosdaq", "ds", "DS_코스닥"),
    ]
    base_uri = html_path.resolve().as_uri()
    jobs: list[tuple[str, Path, Path, str, int]] = []

    for key, fund_id, label in order:
        if key not in results:
            continue
        jobs.append((
            label,
            REPORTS / f"{label}_{prev_tag}_{curr_tag}.tmp.png",
            REPORTS / f"{label}_{prev_tag}_{curr_tag}.png",
            f"{base_uri}?telegram=1&fund={fund_id}",
            _estimate_telegram_height(results[key]),
        ))

    for label, temp_out, out, url, height in jobs:
        if not _capture_html_png(browser, url, temp_out, height):
            log.warning(f"  ETF PNG 생성 실패({label}) — 다음 이미지 계속 진행")
            failed.append(label)
            continue

        try:
            if out.exists():
                out.unlink()
            temp_out.replace(out)
            created.append(out)
            log.info(f"  ETF별 PNG 생성: {out.name}")
        except OSError as e:
            log.warning(f"  ETF별 PNG 교체 실패({label}): {e}")
            failed.append(label)
            try:
                if temp_out.exists():
                    temp_out.unlink()
            except OSError:
                pass

    if created:
        old_outputs = list(REPORTS.glob(f"텔레그램_*_{prev_tag}_{curr_tag}.png"))
        for legacy in old_outputs:
            try:
                legacy.unlink()
                log.info(f"  이전 형식 PNG 정리: {legacy.name}")
            except OSError as e:
                log.warning(f"  이전 형식 PNG 정리 실패({legacy.name}): {e}")

    if failed:
        log.warning("  PNG 생성 실패 항목: " + ", ".join(failed))
    log.info(f"  PNG 생성 결과: 성공 {len(created)}개 / 요청 {len(jobs)}개")
    return created

# ══════════════════════════════════════════════════════════════════════════
# 메인
# ══════════════════════════════════════════════════════════════════════════

def parse_args():
    p = argparse.ArgumentParser(description="ETF 일간 변화 비교 + HTML 리포트 자동 생성")
    p.add_argument("--force-refresh", action="store_true", help="캐시 무시 재다운로드")
    p.add_argument("--date", type=str, default=None, help="기준일 (YYYY-MM-DD)")
    p.add_argument("--no-html", action="store_true", help="HTML 생성 생략")
    p.add_argument("--no-open", action="store_true", help="생성된 통합보고서/HTML 자동 열기 생략")
    p.add_argument("--no-telegram-images", action="store_true", help="텔레그램용 PNG 생성 생략")
    p.add_argument("--no-alert", action="store_true", help="텔레그램 텍스트 알림 생략")
    p.add_argument("--alert-deadline", type=str, default="09:30",
                   help="이 시각(KST, HH:MM)까지 5개 ETF가 안 모이면 모인 것만 알림 전송")
    p.add_argument("--alert-dry-run", action="store_true", help="알림 문구만 화면에 출력(전송·기록 없음)")
    return p.parse_args()

def open_generated_reports(paths):
    """이번 실행에서 생성된 보고서만 기본 연결 프로그램으로 연다."""
    for path in paths:
        try:
            if os.name == "nt":
                os.startfile(str(Path(path).resolve()))
            else:
                import webbrowser
                webbrowser.open(Path(path).resolve().as_uri())
            log.info(f"보고서 열기: {path}")
        except Exception as e:
            log.warning(f"보고서 자동 열기 실패 (파일은 저장됨): {path}: {e}")


# ── 텔레그램 텍스트 알림 (수량 변화·비중 증가만) ──────────────────────────────
# 봇 토큰·chat id는 저장소 밖 파일(~/.etf_telegram.env) 또는 환경변수에서만 읽는다.
#   ETF_TG_BOT_TOKEN=...   ETF_TG_CHAT_ID=...
ALERT_ENV = Path.home() / ".etf_telegram.env"
ALERT_STATE = LOGS / "alert_sent.json"
PAGE_URL = "https://sonjidol4-source.github.io/etf-compare/"


# 수급 레이더·피어앤펄스가 쓰는 봇 설정(Windows 계정으로 암호화된 파일). 토큰을 복사하지 않고 여기서 바로 읽는다.
#  - entry-telegram.dpapi : 개인 알림 (기본)
#  - board-telegram.dpapi : 수급레이더 채널로 보내고 싶을 때 ETF_TG_DPAPI_FILE 환경변수로 지정
RADAR_DPAPI_DIR = BASE.parent.parent / "kiwoom-flow-radar" / "data"


def _load_radar_dpapi(name: str) -> Tuple[Optional[str], Optional[str]]:
    try:
        import ctypes
        from ctypes import wintypes

        raw = bytes.fromhex((RADAR_DPAPI_DIR / name).read_text(encoding="utf-8").strip())

        class Blob(ctypes.Structure):
            _fields_ = [("cbData", wintypes.DWORD), ("pbData", ctypes.POINTER(ctypes.c_char))]

        buf = ctypes.create_string_buffer(raw, len(raw))
        src = Blob(len(raw), ctypes.cast(buf, ctypes.POINTER(ctypes.c_char)))
        out = Blob()
        if not ctypes.windll.crypt32.CryptUnprotectData(ctypes.byref(src), None, None, None, None, 0, ctypes.byref(out)):
            return None, None
        try:
            cfg = json.loads(ctypes.string_at(out.pbData, out.cbData).decode("utf-8"))
        finally:
            ctypes.windll.kernel32.LocalFree(out.pbData)
        return str(cfg.get("token") or "") or None, str(cfg.get("chat_id") or "") or None
    except Exception:
        return None, None


def _load_alert_dests() -> list:
    """알림 받을 곳 목록 [(이름, 토큰, chat_id)].
    1) 환경변수/~/.etf_telegram.env 가 있으면 그 한 곳만
    2) 없으면 수급 레이더 설정: 개인(entry) + 수급레이더 채널(board). 환경변수 ETF_TG_DPAPI_FILE로 쉼표 구분 지정 가능."""
    cfg = {k: os.environ.get(k) for k in ("ETF_TG_BOT_TOKEN", "ETF_TG_CHAT_ID")}
    if ALERT_ENV.exists():
        for line in ALERT_ENV.read_text(encoding="utf-8-sig").splitlines():
            if "=" in line and not line.lstrip().startswith("#"):
                k, v = line.split("=", 1)
                k, v = k.strip(), v.strip().strip('"').strip("'")
                if k in cfg and not cfg[k]:
                    cfg[k] = v
    if cfg["ETF_TG_BOT_TOKEN"] and cfg["ETF_TG_CHAT_ID"]:
        return [("env", cfg["ETF_TG_BOT_TOKEN"], cfg["ETF_TG_CHAT_ID"])]
    names = [n.strip() for n in (os.environ.get("ETF_TG_DPAPI_FILE") or
                                 "entry-telegram.dpapi,board-telegram.dpapi").split(",") if n.strip()]
    dests, seen = [], set()
    for n in names:
        t, c = _load_radar_dpapi(n)
        if t and c and (t, c) not in seen:  # 두 파일이 같은 곳이면 한 번만
            seen.add((t, c))
            dests.append((n.replace(".dpapi", ""), t, c))
    return dests


# 굵게+밑줄로 강조하는 기준: 신규 편입, 또는 증가율이 아래 값 이상
WEIGHT_RATE_HI = 20.0   # 비중 증가율(%) = 비중 증가폭 ÷ 전일 비중
QTY_RATE_HI = 10.0      # 수량 증가율(%) = 수량 증가분 ÷ 전일 수량


def _hl(text: str, on: bool) -> str:
    t = escape(text)
    return f"<b><u>{t}</u></b>" if on else t


def _build_alert_text(key: str, res: dict, wlimit: int = 5, qlimit: int = 8) -> str:
    """ETF 한 개의 '비중 증가'와 '수량 변화' 텍스트(텔레그램 HTML). 현금은 제외한다.
    신규 편입·증가율 높은 종목은 굵게+밑줄."""
    title = f"{ETFS[key]['short_label']}  {res['_prev_d']:%m/%d}→{res['_curr_d']:%m/%d}"
    lines = [f"■ <b>{escape(title)}</b>"]

    ups = [x for x in res.get("up", []) if x["d"] > 0 and not _is_cash(x["n"])]
    lines.append(f"▲ 비중 증가 TOP{min(len(ups), wlimit)}" if ups else "▲ 비중 증가")
    for x in ups[:wlimit]:
        new = x["p"] == 0
        rate = None if new else x["d"] / x["p"] * 100
        tail = f"{x['d']:+.2f}%p ({x['p']:.2f}→{x['c']:.2f}"
        tail += ")" if new else f", {rate:+.0f}%)"
        hi = new or rate >= WEIGHT_RATE_HI
        lines.append(" · " + _hl(f"{x['n']}{' [신규]' if new else ''} {tail}", hi))
    if not ups:
        lines.append(" · 없음")

    q = [x for x in res.get("qty_chg", []) if not _is_cash(x["n"])]
    for label, up in (("수량 증가", True), ("수량 감소", False)):
        items = [x for x in q if (x["dq"] > 0) == up]
        items.sort(key=lambda x: abs(x.get("d") or 0), reverse=True)
        lines.append(f"{'🔼' if up else '🔽'} {label} ({len(items)})")
        for x in items[:qlimit]:
            new = up and x.get("qp") == 0
            rate = x.get("pct")
            txt = f"{x['n']} {x['dq']:+,}주"
            if new:
                txt += " [신규]"
            elif up and rate is not None:
                txt += f" ({rate:+.0f}%)"
            hi = up and (new or (rate is not None and rate >= QTY_RATE_HI))
            lines.append(" · " + _hl(txt, hi))
        if len(items) > qlimit:
            lines.append(f" · 외 {len(items) - qlimit}종목")
        if not items:
            lines.append(" · 없음")
    return "\n".join(lines)


def _chunk_alert_blocks(blocks: list, header: str = "", with_url: bool = True) -> list:
    """텔레그램 한도(4096자)를 넘지 않게 ETF 단위로 나눈다."""
    chunks, cur = [], header
    for b in blocks:
        if cur and len(cur) + len(b) + 2 > 3500:
            chunks.append(cur)
            cur = ""
        cur = f"{cur}\n\n{b}" if cur else b
    if cur:
        chunks.append(cur)
    if with_url:
        chunks[-1] += f"\n\n{PAGE_URL}"
    return chunks


def send_telegram_alerts(results: dict, curr_d: date, dry_run: bool = False,
                         deadline: str = "09:30") -> None:
    """기준일 자료가 5개 ETF 모두 모였을 때 한 번에 보낸다.
    마감 시각(KST)이 지나도 못 모이면 모인 것만 보내고, 나머지는 늦게 모이는 대로 따로 보낸다.
    받는 곳마다 (ETF, 기준일) 전송 기록을 따로 두어 같은 내용을 두 번 보내지 않는다."""
    fresh = [k for k in HTML_ORDER if k in results and results[k]["_curr_d"] == curr_d]
    missing = [ETFS[k]["short_label"] for k in HTML_ORDER if k not in fresh]

    if dry_run:  # 문구만 확인: 모든 ETF를 한 번 출력
        keys = [k for k in HTML_ORDER if k in results]
        print("\n\n──────\n\n".join(_chunk_alert_blocks([_build_alert_text(k, results[k]) for k in keys])))
        return

    now_hm = datetime.now(KST).strftime("%H:%M")
    if missing and now_hm < deadline:
        log.info(f"텔레그램 알림 대기: 기준일({curr_d}) 자료 미수집 {', '.join(missing)} "
                 f"(전부 모이거나 {deadline}이 되면 전송)")
        return
    if not fresh:
        log.info("텔레그램 알림: 기준일 자료가 있는 ETF 없음")
        return

    dests = _load_alert_dests()
    if not dests:
        log.info("텔레그램 알림 생략: 받는 곳 설정 없음")
        return
    try:
        state = json.loads(ALERT_STATE.read_text(encoding="utf-8")) if ALERT_STATE.exists() else {}
    except Exception:
        state = {}
    if state and any(isinstance(v, str) for v in state.values()):  # 옛 형식(받는 곳 구분 없음) 이전
        state = {"entry-telegram": state}

    for name, token, chat_id in dests:
        done = state.setdefault(name, {})
        todo = [k for k in fresh if done.get(k) != curr_d.isoformat()]
        if not todo:
            log.info(f"텔레그램 알림[{name}]: 새로 알릴 ETF 없음")
            continue
        header = ""
        if missing:
            header = f"※ 아직 자료가 올라오지 않은 곳: {escape(', '.join(missing))}"
        # 수급레이더 채널은 다른 사람도 보므로 GitHub 페이지 주소는 빼고 보낸다
        chunks = _chunk_alert_blocks([_build_alert_text(k, results[k]) for k in todo], header,
                                     with_url=name != "board-telegram")
        ok_all = True
        for c in chunks:
            try:
                r = requests.post(
                    f"https://api.telegram.org/bot{token}/sendMessage",
                    data={"chat_id": chat_id, "text": c, "parse_mode": "HTML",
                          "disable_web_page_preview": "true"},
                    timeout=20,
                )
                ok = r.status_code == 200
                reason = f"HTTP {r.status_code}"
            except Exception as e:  # 예외 메시지에 토큰이 든 URL이 섞이므로 종류만 기록
                ok, reason = False, type(e).__name__
            if not ok:
                log.warning(f"텔레그램 전송 실패[{name}]: {reason}")
                ok_all = False
                break
        if ok_all:
            for k in todo:
                done[k] = curr_d.isoformat()
            log.info(f"텔레그램 알림 전송 완료[{name}]: {', '.join(ETFS[k]['short_label'] for k in todo)}")
        ALERT_STATE.write_text(json.dumps(state, ensure_ascii=False, indent=1), encoding="utf-8")


def main():
    args = parse_args()

    base = None
    if args.date:
        try:
            base = datetime.strptime(args.date, "%Y-%m-%d").date()
        except ValueError:
            log.error(f"잘못된 날짜 형식: {args.date} (YYYY-MM-DD 필요)")
            return

    if KR_HOLIDAYS is None:
        log.warning("'holidays' 미설치 — 한국 공휴일 미고려. pip install holidays 권장")

    prev_d, curr_d = auto_select_dates(base, force_refresh=args.force_refresh)
    log.info(f"비교 날짜: {prev_d} (전일) → {curr_d} (당일)")
    if args.force_refresh:
        log.info("강제 재다운로드 모드")

    generated_paths = []
    completed_reports = {}
    html_results = {}  # HTML 생성용 데이터 누적

    for key in ETFS:
        log.info(f"── {ETFS[key]['name']} ──")
        try:
            # ETF별 독립적으로 최신 유효 날짜 탐색
            etf_prev_d, etf_curr_d = find_etf_dates(
                key, curr_d, force_refresh=args.force_refresh
            )
            if etf_curr_d is None:
                log.warning(f"  [건너뜀] {key} 유효 데이터 없음")
                continue

            # find_etf_dates()에서 이미 정확한 날짜의 파일을 다운로드하고
            # 실제 데이터까지 검증했다. --force-refresh를 다시 넘기면 같은 파일을
            # 연속으로 두 번 내려받다가 두 번째 요청의 일시 오류로 ETF가 누락될 수 있다.
            # 여기서는 방금 검증한 로컬 파일을 재사용한다.
            prev_file, prev_url = download_file(key, etf_prev_d, force_refresh=False)
            curr_file, curr_url = download_file(key, etf_curr_d, force_refresh=False)

            if prev_file is None:
                log.warning(f"  [건너뜀] {key} 전일 파일 없음")
                continue
            if curr_file is None:
                log.warning(f"  [건너뜀] {key} 당일 파일 없음")
                continue

            prev_df = normalize_file(key, prev_file)
            curr_df = normalize_file(key, curr_file)

            # 디버그: 파싱 결과 즉시 확인
            log.info(f"  [{key}] normalize 결과: prev={len(prev_df)}행, curr={len(curr_df)}행")
            if not prev_df.empty:
                log.info(f"  [{key}] prev 컬럼: {list(prev_df.columns)}")
            if not curr_df.empty:
                log.info(f"  [{key}] curr 컬럼: {list(curr_df.columns)}")

            if prev_df.empty:
                log.warning(f"  [건너뜀] {key} 전일 데이터 없음 (normalize 결과 빈 DataFrame)")
                continue
            if curr_df.empty:
                log.warning(f"  [건너뜀] {key} 당일 데이터 없음 (normalize 결과 빈 DataFrame)")
                continue

            log.info(f"  {key}: {etf_prev_d} → {etf_curr_d} ({len(prev_df)}→{len(curr_df)}종목)")

            for _df, _fname in [
                (prev_df, NORM / f"{key}_{etf_prev_d.isoformat()}.csv"),
                (curr_df, NORM / f"{key}_{etf_curr_d.isoformat()}.csv"),
            ]:
                try:
                    _df.to_csv(_fname, index=False, encoding="utf-8-sig")
                except PermissionError:
                    log.warning(f"  [경고] {_fname.name} 저장 실패 — 파일 열려있음")

            full, added, removed, inc, dec, qty_inc, qty_dec, has_qty = compare(prev_df, curr_df)
            try:
                full.to_csv(REPORTS / f"changes_{key}_{etf_curr_d.isoformat()}.csv",
                            index=False, encoding="utf-8-sig")
            except PermissionError:
                log.warning(f"  [경고] changes_{key} 저장 실패 — 파일 열려있음")

            report = write_report(
                key, etf_prev_d, etf_curr_d, curr_df, added, removed, inc, dec,
                qty_inc, qty_dec, (prev_url, curr_url), has_qty,
            )
            completed_reports[key] = report
            log.info(f"  완료: {report}")

            # HTML 데이터 누적 (실제 날짜 함께 전달)
            html_data = build_html_data(full, curr_df, has_qty)
            html_data["_prev_d"] = etf_prev_d
            html_data["_curr_d"] = etf_curr_d
            html_data["_curr_df"] = curr_df.copy()
            html_results[key] = html_data

        except Exception as e:
            log.exception(f"  [오류] {key} 처리 중 예외: {e}")

    if completed_reports:
        combined_path = write_combined_report(completed_reports, curr_d)
        generated_paths.append(combined_path)
        log.info(f"ETF 통합 메모장 저장: {combined_path}")

    # ── HTML 리포트 생성 ──
    if not args.no_html and html_results:
        try:
            html_path = generate_html_report(html_results, prev_d, curr_d)
            generated_paths.append(html_path)
            log.info(f"\n📄 HTML 리포트 생성: {html_path}")
            if not args.no_telegram_images:
                telegram_paths = generate_telegram_images(
                    html_path, html_results, prev_d, curr_d
                )
                if telegram_paths:
                    log.info("📱 텔레그램에서 바로 볼 PNG 생성 완료:")
                    for p in telegram_paths:
                        log.info(f"   - {p}")
        except Exception as e:
            log.exception(f"HTML 생성 실패: {e}")
    elif args.no_html:
        log.info("HTML 생성 생략 (--no-html)")
    else:
        log.warning("처리된 ETF 없음 → HTML 생성 생략")

    if html_results and not args.no_alert:
        try:
            send_telegram_alerts(html_results, curr_d, dry_run=args.alert_dry_run,
                                 deadline=args.alert_deadline)
        except Exception as e:
            log.warning(f"텔레그램 알림 처리 중 오류(무시): {type(e).__name__}: {e}")

    if not args.no_open:
        open_generated_reports(generated_paths)

    # 모든 ETF가 실패하면 자동화 시스템이 감지할 수 있도록 비정상 종료
    if not html_results:
        log.error("처리 성공한 ETF가 없습니다. 종료 코드 1로 종료합니다.")
        sys.exit(1)

if __name__ == "__main__":
    main()
