"""알림 발송 공용 모듈 (2026-12-09: ntfy 전용, 텔레그램 발송 없음).

.env의 NTFY_TOPIC으로 ntfy 푸시만 보낸다. 설정이 없거나 잘못되면 보내지 않고 콘솔 출력만 한다 (텔레그램으로 대신 보내지 않음).
- NTFY_TOPIC  (필수, 16~64자 영문·숫자·-·_ : 공개 서버에서는 토픽 이름이 곧 비밀번호)
- NTFY_SERVER (선택, 기본 https://ntfy.sh)
- NTFY_TOKEN  (선택, Bearer 토큰)
send_notification(click_url=...)을 주면 ntfy Click/Actions 헤더로 링크(노션 페이지)를 붙인다.
텔레그램용 HTML(<b>, <a href> 등)은 ntfy에서 일반 텍스트로 바꾼다. ntfy 메시지 본문 한도(4096바이트)를 넘으면 줄 단위로 나눠 보낸다.
토픽·토큰은 화면 출력에 남기지 않는다.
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
_LINK_RE = re.compile(r"""<a\s+[^>]*href=["']([^"']+)["'][^>]*>(.*?)</a>""", re.IGNORECASE | re.DOTALL)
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
        print("⚠️ NTFY_TOPIC 규칙 밖 (16~64자, 영문·숫자·-·_만) -> 발송하지 않음")
        return None
    server = (os.environ.get("NTFY_SERVER", "").strip() or DEFAULT_NTFY_SERVER).rstrip("/")
    if not server.startswith("https://"):
        print("⚠️ NTFY_SERVER는 https://만 허용 -> 발송하지 않음")
        return None
    return {"url": f"{server}/{topic}", "topic": topic, "token": os.environ.get("NTFY_TOKEN", "").strip()}


def _hide(s: str, cfg: dict) -> str:
    for secret in (cfg["topic"], cfg["token"]):
        if secret:
            s = s.replace(secret, "***")
    return s


def send_ntfy(text: str, cfg: dict, title: str = "market-signal", timeout: float = 10,
              click_url: Optional[str] = None) -> bool:
    headers = {"Title": title, "Content-Type": "text/plain; charset=utf-8"}
    if cfg["token"]:
        headers["Authorization"] = f"Bearer {cfg['token']}"
    if click_url and click_url.startswith("https://"):
        # 알림을 누르면 링크가 열리고(Click), 알림에 'Notion' 버튼도 붙는다(Actions). 헤더는 ASCII만 가능.
        headers["Click"] = click_url
        headers["Actions"] = f"view, Notion, {click_url}"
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


def send_notification(text: str, bot_token: str = "", chat_id: str = "",
                      click_url: Optional[str] = None) -> bool:
    """ntfy로만 보낸다. 성공하면 True. bot_token·chat_id는 호출부 호환용 (쓰지 않음).
    click_url이 있으면 알림 탭/버튼으로 그 링크(노션 페이지)를 연다."""
    cfg = _ntfy_config()
    if cfg is None:
        print("ℹ️ NTFY_TOPIC 설정이 없어 알림을 보내지 않고 콘솔 출력만 합니다.")
        return False
    return send_ntfy(text, cfg, click_url=click_url)
