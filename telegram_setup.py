"""텔레그램 알림 1회 설정: 봇 토큰 입력 → chat id 자동 확인 → ~/.etf_telegram.env 저장 → 시험 메시지.

사전 준비
 1) 텔레그램에서 @BotFather → /newbot → 토큰 받기
 2) 방금 만든 봇을 검색해 들어가서 "시작"(또는 아무 말)을 한 번 보내기
 3) 이 파일 실행:  python telegram_setup.py
토큰은 화면에 보이지 않게 입력받고, 저장소 밖(홈 폴더)에만 저장한다.
"""
import getpass
import sys
from pathlib import Path

import requests

ENV = Path.home() / ".etf_telegram.env"


def main() -> int:
    token = getpass.getpass("봇 토큰 붙여넣기 (입력은 보이지 않음): ").strip()
    if not token:
        print("토큰이 비어 있습니다.")
        return 1
    api = f"https://api.telegram.org/bot{token}"
    try:
        me = requests.get(f"{api}/getMe", timeout=15).json()
        if not me.get("ok"):
            print("토큰이 올바르지 않습니다.")
            return 1
        print(f"봇 확인: @{me['result']['username']}")
        ups = requests.get(f"{api}/getUpdates", timeout=15).json().get("result", [])
    except requests.RequestException as e:
        print(f"연결 실패: {type(e).__name__}")
        return 1
    chats = {}
    for u in ups:
        m = u.get("message") or u.get("channel_post") or {}
        c = m.get("chat")
        if c and c.get("type") == "private":
            chats[c["id"]] = c.get("first_name") or c.get("username") or "?"
    if not chats:
        print("봇에게 보낸 메시지가 없습니다. 텔레그램에서 봇에게 아무 말이나 보낸 뒤 다시 실행하세요.")
        return 1
    chat_id, who = list(chats.items())[-1]
    ENV.write_text(f"ETF_TG_BOT_TOKEN={token}\nETF_TG_CHAT_ID={chat_id}\n", encoding="utf-8")
    print(f"저장 완료: {ENV}  (받는 사람: {who})")
    r = requests.post(f"{api}/sendMessage",
                      data={"chat_id": chat_id, "text": "ETF 알림 설정 완료. 평일 아침 수량 변화·비중 증가를 보내드립니다."},
                      timeout=15)
    print("시험 메시지 전송:", "성공" if r.status_code == 200 else f"실패 HTTP {r.status_code}")
    return 0 if r.status_code == 200 else 1


if __name__ == "__main__":
    sys.exit(main())
