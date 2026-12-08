"""알림 발송 공용 모듈 (2026-12-09: 텔레그램 -> ntfy 푸시).

.env에 NTFY_TOPIC이 있으면 ntfy로 보내고, 없으면 기존처럼 텔레그램 sendMessage로 보낸다.
- NTFY_TOPIC  (필수, 16~64자 영문·숫자·-·_ : 공개 서버에서는 토픽 이름이 곧 비밀번호)
- NTFY_SERVER (선택, 기본 https://ntfy.sh)
- NTFY_TOKEN  (선택, Bearer 토큰)
텔레그램용 HTML(<b>, <a href> 등)은 ntfy에서 일반 텍스트로 바꾼다. ntfy 메시지 본문 한도(4096바이트)를 넘으면 줄 단위로 나눠 보낸다.
토픽·토큰은 화면 출력에 남기지 않는다. 명령 수신(getUpdates)은 이 모듈과 무관하다 (텔레그램 그대로).
"""
from __future__ import annotations

import html
import os
import re
from typing import List, Optional

import requests

DEFAULT_NTFY_SERVER = "https://ntfy.sh"
NTFY_MAX_BYTES = 3900  # ntfy.sh 본문 4096바이트 초과 시 첨부파일로 바뀜 -> 여유 두고 분할
_TOPIC_RE = re.compile(r"[A-Za-z0-9_-]{16,64}")
_LINK_RE = re.compile(r'<a\s+[^>]*href="([^"]+)"[^>]*>(.*?)</a>', re.IGNORECASE | re.DOTALL)
_BR_RE = re.compile(r"<br\s*/?>", re.IGNORECASE)
_TAG_RE = re.compile(r"<[^>]+>")


def html_to_text(text: str) -> str:
    """텔레그램 HTML -> 일반 텍스트. 링크는 '글자 (주소)'로 남긴다."""
    def link(m: re.Match) -> str:
        url, label = m.group(1), _TAG_RE.sub("", m.group(2)).strip()
        return f"{label} ({url})" if label and label != url else url

    s = _LINK_RE.sub(link, text)
    s = _BR_RE.sub("\n", s)
    s = _TAG_RE.sub("", s)
    return html.unescape(s)


def split_by_bytes(text: str, limit: int = NTFY_MAX_BYTES) -> List[str]:
    """줄 단위로 limit 바이트 이하 조각으로 나눈다 (한 줄이 넘치면 글자 단위로 자름)."""
    chunks: List[str] = []
    cur = ""
    for line in text.split("\n"):
        while len(line.encode("utf-8")) > limit:  # 아주 긴 한 줄
            cut = len(line)
            while len(line[:cut].encode("utf-8")) > limit:
                cut -= max(1, cut // 10)
            if cur:
                chunks.append(cur)
                cur = ""
            chunks.append(line[:cut])
            line = line[cut:]
        cand = f"{cur}\n{line}" if cur else line
        if len(cand.encode("utf-8")) > limit:
            chunks.append(cur)
            cur = line
        else:
            cur = cand
    if cur.strip():
        chunks.append(cur)
    return chunks or [""]


def _ntfy_config() -> Optional[dict]:
    topic = os.environ.get("NTFY_TOPIC", "").strip()
    if not topic:
        return None
    if not _TOPIC_RE.fullmatch(topic):
        print("⚠️ NTFY_TOPIC 규칙 밖 (16~64자, 영문·숫자·-·_만) -> 텔레그램 설정으로 대신 시도")
        return None
    server = (os.environ.get("NTFY_SERVER", "").strip() or DEFAULT_NTFY_SERVER).rstrip("/")
    if not server.startswith("https://"):
        print("⚠️ NTFY_SERVER는 https://만 허용 -> 텔레그램 설정으로 대신 시도")
        return None
    return {"url": f"{server}/{topic}", "topic": topic, "token": os.environ.get("NTFY_TOKEN", "").strip()}


def _hide(s: str, cfg: dict) -> str:
    for secret in (cfg["topic"], cfg["token"]):
        if secret:
            s = s.replace(secret, "***")
    return s


def send_ntfy(text: str, cfg: dict, title: str = "market-signal", timeout: float = 10) -> bool:
    headers = {"Title": title, "Content-Type": "text/plain; charset=utf-8"}
    if cfg["token"]:
        headers["Authorization"] = f"Bearer {cfg['token']}"
    parts = split_by_bytes(html_to_text(text).strip())
    ok = True
    for i, part in enumerate(parts, 1):
        h = dict(headers)
        if len(parts) > 1:
            h["Title"] = f"{title} ({i}/{len(parts)})"
        try:
            res = requests.post(cfg["url"], data=part.encode("utf-8"), headers=h, timeout=timeout)
            if not 200 <= res.status_code < 300:
                print(f"⚠️ ntfy 발송 실패 ({res.status_code}): {_hide(res.text[:200], cfg)}")
                ok = False
        except Exception as e:  # noqa: BLE001
            print(f"⚠️ ntfy 통신 오류: {type(e).__name__}: {_hide(str(e), cfg)}")
            ok = False
    return ok


def send_telegram_raw(text: str, bot_token: str, chat_id: str, timeout: float = 10) -> bool:
    if not bot_token or not chat_id:
        print("ℹ️ 알림 설정(NTFY_TOPIC 또는 텔레그램 토큰·Chat ID)이 없어 콘솔 출력만 수행합니다.")
        return False
    url = f"https://api.telegram.org/bot{bot_token}/sendMessage"
    payload = {"chat_id": chat_id, "text": text[:4000], "parse_mode": "HTML", "disable_web_page_preview": True}
    try:
        res = requests.post(url, data=payload, timeout=timeout)
        if res.status_code == 200:
            return True
        print(f"⚠️ 텔레그램 발송 실패 ({res.status_code}): {res.text[:200]}")
        return False
    except Exception as e:  # noqa: BLE001
        print(f"⚠️ 텔레그램 통신 오류: {type(e).__name__}")
        return False


def send_notification(text: str, bot_token: str = "", chat_id: str = "") -> bool:
    """NTFY_TOPIC이 있으면 ntfy, 없으면 텔레그램. 성공하면 True."""
    cfg = _ntfy_config()
    if cfg is not None:
        return send_ntfy(text, cfg)
    return send_telegram_raw(text, bot_token, chat_id)
