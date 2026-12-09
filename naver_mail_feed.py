#!/usr/bin/env python3
"""
네이버 메일 피드 — 로컬 IMAP 뷰어 (화면은 index.html)

실행:  python3 naver_mail_feed.py
접속:  http://127.0.0.1:8765  (자동으로 열림)

- 표준 라이브러리만 사용 (pip 설치 불필요)
- 메일을 열면 읽음 처리 (목록 hover 버튼, 본문 버튼, U 키로 안 읽음 되돌리기). 삭제·이동은 하지 않음
- 아이디/비밀번호는 이 프로세스 메모리에만 보관, imap.naver.com 외에는 전송하지 않음
"""
import base64
import email
import imaplib
import json
import re
import sys
import threading
import webbrowser
from pathlib import Path
from email import policy
from email.utils import getaddresses, parsedate_to_datetime
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import parse_qs, quote, urlparse

HOST, PORT = "127.0.0.1", 8765
IMAP_HOST, IMAP_PORT = "imap.naver.com", 993
PAGE_SIZE = 30
INDEX_PATH = Path(__file__).with_name("index.html")  # 화면. 요청마다 읽어서 고치면 새로고침만 하면 됨

LOGIN_HINT = (
    "로그인 실패: 아이디/비밀번호를 확인하세요. "
    "① 네이버 메일 > 환경설정 > POP3/IMAP 설정에서 'IMAP/SMTP 사용'을 켜야 하고, "
    "② 2단계 인증을 쓰는 계정은 일반 비밀번호 대신 '애플리케이션 비밀번호'를 입력해야 합니다."
)


# ───────────────────────── IMAP ─────────────────────────
def _decode_bytes(data, charset):
    for cs in (charset, "utf-8", "cp949"):
        if not cs:
            continue
        try:
            return data.decode(cs)
        except (LookupError, UnicodeDecodeError):
            continue
    return data.decode("utf-8", errors="replace")


def _part_text(part):
    if part is None:
        return None
    try:
        return part.get_content()
    except (LookupError, UnicodeError, KeyError, AssertionError):
        payload = part.get_payload(decode=True) or b""
        return _decode_bytes(payload, part.get_content_charset())


def _header(msg, name):
    try:
        return str(msg.get(name, "") or "")
    except Exception:
        return ""


def _from(msg):
    raw = _header(msg, "From")
    addrs = getaddresses([raw])
    if addrs and (addrs[0][0] or addrs[0][1]):
        name, addr = addrs[0]
        return {"name": name or addr, "addr": addr}
    return {"name": raw or "(보낸 사람 없음)", "addr": ""}


def _date(msg):
    try:
        return parsedate_to_datetime(_header(msg, "Date")).isoformat()
    except Exception:
        return None


class Mailbox:
    def __init__(self):
        self.lock = threading.Lock()
        self.conn = None
        self.user = None
        self.pw = None

    def _connect(self, user, pw):
        c = imaplib.IMAP4_SSL(IMAP_HOST, IMAP_PORT, timeout=30)
        c.login(user, pw)
        return c

    def _close(self):
        if self.conn is not None:
            try:
                self.conn.logout()
            except Exception:
                pass
        self.conn = None

    def login(self, user, pw):
        with self.lock:
            self._close()
            self.conn = self._connect(user, pw)
            self.user, self.pw = user, pw

    def logout(self):
        with self.lock:
            self._close()
            self.user = self.pw = None

    def _run(self, fn):
        with self.lock:
            if not self.user:
                raise PermissionError("로그인이 필요합니다.")
            for attempt in (0, 1):
                try:
                    if self.conn is None:
                        self.conn = self._connect(self.user, self.pw)
                    return fn(self.conn)
                except (imaplib.IMAP4.abort, OSError):
                    # 연결 끊김(타임아웃 등) → 한 번 재접속
                    self._close()
                    if attempt:
                        raise

    def list_mails(self, before=None, after=None, q="", unread=False):
        def fn(c):
            c.select("INBOX", readonly=True)
            unseen = len(_search(c, ["UNSEEN"]))
            base = ["UNSEEN"] if unread else ["ALL"]
            if q:
                # 보낸 사람 또는 제목. 한글은 literal 로 보내야 해서 한 번에 하나씩 찾고 합침
                uids = _search(c, base, "FROM", q) | _search(c, base, "SUBJECT", q)
            else:
                uids = _search(c, base)
            uids = sorted(uids)
            if before:
                uids = [u for u in uids if u < before]
            if after:
                uids = [u for u in uids if u > after]
            page = uids[-PAGE_SIZE:][::-1]
            if not page:
                return {"items": [], "more": False, "unseen": unseen}
            _, data = c.uid(
                "fetch",
                ",".join(map(str, page)),
                "(UID FLAGS RFC822.SIZE BODY.PEEK[HEADER.FIELDS (FROM SUBJECT DATE)])",
            )
            found = {}
            for part in data:
                if not isinstance(part, tuple):
                    continue
                meta = part[0].decode(errors="replace")
                m = re.search(r"UID (\d+)", meta)
                if not m:
                    continue
                uid = int(m.group(1))
                flags = re.search(r"FLAGS \(([^)]*)\)", meta)
                size = re.search(r"RFC822\.SIZE (\d+)", meta)
                msg = email.message_from_bytes(part[1], policy=policy.default)
                found[uid] = {
                    "uid": uid,
                    "from": _from(msg),
                    "subject": _header(msg, "Subject") or "(제목 없음)",
                    "date": _date(msg),
                    "unread": bool(flags) and "\\Seen" not in flags.group(1),
                    "size": int(size.group(1)) if size else None,
                }
            items = [found[u] for u in page if u in found]
            return {"items": items, "more": len(uids) > PAGE_SIZE, "unseen": unseen}

        return self._run(fn)

    def get_mail(self, uid):
        def fn(c):
            c.select("INBOX")
            _, data = c.uid("fetch", str(uid), "(BODY.PEEK[])")
            raw = next((p[1] for p in data if isinstance(p, tuple)), None)
            if raw is None:
                raise LookupError("메일을 찾을 수 없습니다.")
            c.uid("store", str(uid), "+FLAGS", "(\\Seen)")  # 열면 읽음 (네이버와 동일)
            msg = email.message_from_bytes(raw, policy=policy.default)

            html_body = _part_text(msg.get_body(preferencelist=("html",)))
            text_body = _part_text(msg.get_body(preferencelist=("plain",)))

            # 본문 안 cid: 인라인 이미지를 data URI로 치환
            if html_body:
                for part in msg.walk():
                    cid = part.get("Content-ID")
                    if cid and part.get_content_maintype() == "image":
                        payload = part.get_payload(decode=True) or b""
                        uri = "data:%s;base64,%s" % (
                            part.get_content_type(),
                            base64.b64encode(payload).decode(),
                        )
                        html_body = html_body.replace("cid:" + cid.strip("<> "), uri)

            attachments = [
                {"name": p.get_filename(), "size": len(p.get_payload(decode=True) or b"")}
                for p in _attachment_parts(msg)
            ]

            return {
                "uid": uid,
                "from": _from(msg),
                "to": _header(msg, "To"),
                "cc": _header(msg, "Cc"),
                "subject": _header(msg, "Subject") or "(제목 없음)",
                "date": _date(msg),
                "html": html_body,
                "text": text_body,
                "attachments": attachments,
            }

        return self._run(fn)

    def set_seen(self, uid, seen):
        def fn(c):
            c.select("INBOX")
            c.uid("store", str(uid), "+FLAGS" if seen else "-FLAGS", "(\\Seen)")

        return self._run(fn)

    def get_attachment(self, uid, idx):
        def fn(c):
            c.select("INBOX", readonly=True)
            _, data = c.uid("fetch", str(uid), "(BODY.PEEK[])")
            raw = next((p[1] for p in data if isinstance(p, tuple)), None)
            parts = _attachment_parts(email.message_from_bytes(raw, policy=policy.default)) if raw else []
            if not 0 <= idx < len(parts):
                raise LookupError("첨부파일을 찾을 수 없습니다.")
            p = parts[idx]
            return p.get_filename(), p.get_content_type(), p.get_payload(decode=True) or b""

        return self._run(fn)


def _search(c, criteria, key=None, text=None):
    if text is not None:
        c.literal = text.encode("utf-8")  # imaplib 이 명령 맨 끝에 {n} literal 로 붙여 보냄
        _, data = c.uid("search", "CHARSET", "UTF-8", *criteria, key)
    else:
        _, data = c.uid("search", None, *criteria)
    return {int(x) for x in (data[0] or b"").split()}


def _attachment_parts(msg):
    # 목록의 i번째와 다운로드의 i번째가 같도록 같은 필터를 쓴다
    return [p for p in msg.iter_attachments() if p.get_filename()]


# 브라우저에서 바로 열어도 안전한 형식만 inline. HTML·SVG 등은 이 서버 출처에서
# 스크립트가 돌아 /api/* 를 읽을 수 있으므로 무조건 다운로드로 보낸다.
INLINE_TYPES = {"application/pdf", "image/png", "image/jpeg", "image/gif", "image/webp"}


MAILBOX = Mailbox()


# ───────────────────────── HTTP ─────────────────────────
class Handler(BaseHTTPRequestHandler):
    def log_message(self, *args):
        pass  # 콘솔 조용히

    def _host_ok(self):
        # DNS rebinding 방지: 로컬 주소로 들어온 요청만 허용
        return self.headers.get("Host", "") in (f"{HOST}:{PORT}", f"localhost:{PORT}")

    def _send(self, code, body, ctype="application/json; charset=utf-8"):
        if isinstance(body, (dict, list)):
            body = json.dumps(body, ensure_ascii=False)
        data = body.encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(data)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(data)

    def _guard(self, fn):
        if not self._host_ok():
            return self._send(403, {"error": "forbidden"})
        try:
            fn()
        except PermissionError as e:
            self._send(401, {"error": str(e)})
        except imaplib.IMAP4.error as e:
            self._send(400, {"error": f"IMAP 오류: {e}"})
        except Exception as e:
            self._send(500, {"error": f"{type(e).__name__}: {e}"})

    def do_GET(self):
        def go():
            u = urlparse(self.path)
            q = parse_qs(u.query)
            if u.path == "/":
                self._send(200, INDEX_PATH.read_text(encoding="utf-8"), "text/html; charset=utf-8")
            elif u.path == "/api/me":
                self._send(200, {"user": MAILBOX.user})
            elif u.path == "/api/list":
                num = lambda k: int(q[k][0]) if q.get(k) else None
                self._send(200, MAILBOX.list_mails(
                    num("before"), num("after"),
                    (q.get("q") or [""])[0].strip(), q.get("unread") == ["1"]))
            elif u.path == "/api/mail":
                self._send(200, MAILBOX.get_mail(int(q["uid"][0])))
            elif u.path == "/api/attachment":
                name, ctype, data = MAILBOX.get_attachment(int(q["uid"][0]), int(q["i"][0]))
                inline = ctype in INLINE_TYPES
                self.send_response(200)
                self.send_header("Content-Type", ctype if inline else "application/octet-stream")
                self.send_header("Content-Disposition",
                                 f"{'inline' if inline else 'attachment'}; filename*=UTF-8''{quote(name)}")
                self.send_header("Content-Length", str(len(data)))
                self.send_header("X-Content-Type-Options", "nosniff")
                self.send_header("Cache-Control", "no-store")
                self.end_headers()
                self.wfile.write(data)
            else:
                self._send(404, {"error": "not found"})

        self._guard(go)

    def do_POST(self):
        def go():
            if not self.headers.get("Content-Type", "").startswith("application/json"):
                return self._send(415, {"error": "JSON 요청만 받습니다."})
            length = int(self.headers.get("Content-Length") or 0)
            body = json.loads(self.rfile.read(length) or b"{}")
            if self.path == "/api/login":
                user = (body.get("user") or "").strip()
                if "@" in user:
                    user = user.split("@")[0]
                try:
                    MAILBOX.login(user, body.get("password") or "")
                except imaplib.IMAP4.error:
                    return self._send(401, {"error": LOGIN_HINT})
                self._send(200, {"user": user})
            elif self.path == "/api/seen":
                MAILBOX.set_seen(int(body["uid"]), bool(body["seen"]))
                self._send(200, {"ok": True})
            elif self.path == "/api/logout":
                MAILBOX.logout()
                self._send(200, {"ok": True})
            else:
                self._send(404, {"error": "not found"})

        self._guard(go)


def main():
    srv = ThreadingHTTPServer((HOST, PORT), Handler)
    url = f"http://{HOST}:{PORT}"
    print(f"메일 피드 실행 중 → {url}  (종료: Ctrl+C)")
    threading.Timer(0.6, lambda: webbrowser.open(url)).start()
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        MAILBOX.logout()
        print("\n종료")
        sys.exit(0)


if __name__ == "__main__":
    main()
