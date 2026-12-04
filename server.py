"""The survey server. Run behind an HTTPS reverse proxy for classroom use."""
import html
import hmac
import io
import json
import os
import re
import secrets
import sqlite3
import time
import urllib.parse
import urllib.request
import uuid
import zipfile
from contextlib import closing
from http.cookies import SimpleCookie
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

ROOT = Path(__file__).resolve().parent
DB = Path(os.environ.get("SURVEY_DB", ROOT / "responses.sqlite3"))
ORIGIN = os.environ.get("SURVEY_ORIGIN", "http://localhost:8000").rstrip("/")
CLIENT = os.environ.get("GOOGLE_CLIENT_ID", "")
SECRET = os.environ.get("GOOGLE_CLIENT_SECRET", "")
TEACHER = os.environ.get("TEACHER_EMAIL", "").strip().lower()
REDIRECT = ORIGIN + "/auth/callback"
QUESTIONS = (2, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16)
ACTIVITIES = {
    "교과서 모둠별 문제풀이", "증명 문제 모둠별 풀이 후 설명하기",
    "침팬지와 대결하는 통계 퀴즈", "상관관계로 주식 투자 전략 짜기",
    "방탈출 게임", "사계몬스터", "합결",
}
LABELS = [
    "수업 태도", "기억에 남는 활동", "활동이 기억에 남은 이유",
    "기억에 남는 문제", "문제가 기억에 남은 이유", "개념 이해에 도움 된 수업",
    "수업 만족도와 이유", "수업의 장점과 이유", "개선 의견", "수업의 특징",
    "수업에서 지킬 점", "좋아하시는 행동", "싫어하시는 행동", "후배에게 조언", "마지막 인사",
]


def connect():
    return sqlite3.connect(DB, timeout=10)


def initialize():
    with closing(connect()) as db, db:
        db.executescript("""
            CREATE TABLE IF NOT EXISTS responses (
                request_id TEXT PRIMARY KEY, student_id TEXT NOT NULL,
                name TEXT NOT NULL, payload TEXT NOT NULL
            );
            CREATE TABLE IF NOT EXISTS sessions (
                token TEXT PRIMARY KEY, expires INTEGER NOT NULL
            );
        """)


def validate(data):
    fields = ["request_id", "student_id", "name", "activity", "score", "consent"]
    fields += [f"q{n}" for n in QUESTIONS]
    if not isinstance(data, dict) or any(not isinstance(data.get(k, ""), str) for k in fields):
        raise ValueError("답변 형식을 확인해 주세요.")
    cleaned = {key: data.get(key, "").strip() for key in fields}
    uuid.UUID(cleaned["request_id"], version=4)
    if not re.fullmatch(r"30[1-5](0[1-9]|1[0-9]|2[0-2])", cleaned["student_id"]):
        raise ValueError("학번은 3학년 1~5반, 01~22번 형식으로 입력해 주세요.")
    if not 1 <= len(cleaned["name"]) <= 40:
        raise ValueError("이름을 확인해 주세요.")
    if (cleaned["activity"] not in ACTIVITIES or cleaned["score"] not in "1 2 3 4 5".split()
            or cleaned["consent"] not in {"yes", "no"}):
        raise ValueError("활동, 만족도, 후배 공유 동의를 선택해 주세요.")
    for n in QUESTIONS:
        value = cleaned[f"q{n}"]
        if len(value) > 4000 or (n != 16 and sum(not c.isspace() for c in value) < 10):
            raise ValueError(f"{n}번 답변의 글자 수를 확인해 주세요.")
    return cleaned


def results():
    with closing(connect()) as db:
        return [json.loads(row[0]) for row in db.execute("SELECT payload FROM responses ORDER BY student_id, rowid")]


def xlsx(records):
    main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    docs = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    rels = "http://schemas.openxmlformats.org/package/2006/relationships"
    content = "http://schemas.openxmlformats.org/package/2006/content-types"
    buffer = io.BytesIO()
    sheets, overrides, links = [], [], []
    with zipfile.ZipFile(buffer, "w", zipfile.ZIP_DEFLATED) as book:
        for n, label in enumerate(LABELS, 2):
            name = f"{n:02d} {label}"
            path = f"worksheets/sheet{n}.xml"
            sheets.append(f'<sheet name="{name}" sheetId="{n}" r:id="rId{n}"/>')
            overrides.append(f'<Override PartName="/xl/{path}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>')
            links.append(f'<Relationship Id="rId{n}" Type="{docs}/worksheet" Target="{path}"/>')
            rows = [[str(n) + ". " + label], ["점수", "이유"] if n == 8 else ["답변"]]
            for record in records:
                if n == 8:
                    rows.append([int(record["score"]), record["q8"]])
                elif n == 3:
                    rows.append([record["activity"]])
                elif record[f"q{n}"]:
                    rows.append([record[f"q{n}"]])
            xml_rows = []
            for index, row in enumerate(rows, 1):
                cells = []
                for column, value in zip("AB", row):
                    ref = f"{column}{index}"
                    if isinstance(value, int):
                        cells.append(f'<c r="{ref}"><v>{value}</v></c>')
                    else:
                        safe = html.escape(re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff\ufffe\uffff]", "", value))
                        cells.append(f'<c r="{ref}" t="inlineStr"><is><t xml:space="preserve">{safe}</t></is></c>')
                xml_rows.append(f'<row r="{index}">' + "".join(cells) + "</row>")
            widths = '<col min="1" max="1" width="32" customWidth="1"/><col min="2" max="2" width="75" customWidth="1"/>' if n == 8 else '<col min="1" max="1" width="90" customWidth="1"/>'
            book.writestr("xl/" + path, f'<worksheet xmlns="{main}"><cols>{widths}</cols><sheetData>' + "".join(xml_rows) + "</sheetData></worksheet>")
        book.writestr("xl/workbook.xml", f'<workbook xmlns="{main}" xmlns:r="{docs}"><sheets>' + "".join(sheets) + "</sheets></workbook>")
        book.writestr("xl/_rels/workbook.xml.rels", f'<Relationships xmlns="{rels}">' + "".join(links) + "</Relationships>")
        book.writestr("_rels/.rels", f'<Relationships xmlns="{rels}"><Relationship Id="rId1" Type="{docs}/officeDocument" Target="xl/workbook.xml"/></Relationships>')
        book.writestr("[Content_Types].xml", f'<Types xmlns="{content}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' + "".join(overrides) + "</Types>")
    return buffer.getvalue()


def response_detail(record):
    e = html.escape
    student = e(record["student_id"] + " " + record["name"])
    consent = "동의" if record["consent"] == "yes" else "미동의"
    answers = [f"<dt>1. 학번과 이름</dt><dd>{student}</dd>"]
    for n, label in enumerate(LABELS, 2):
        value = record["activity"] if n == 3 else record[f"q{n}"]
        if n == 8:
            value = record["score"] + "점 · " + value
        answers.append(f"<dt>{n}. {label}</dt><dd>{e(value) or '작성하지 않음'}</dd>")
    return f"""<!doctype html><html lang="ko"><meta charset="utf-8">
    <meta name="viewport" content="width=device-width, initial-scale=1"><title>학생별 설문 응답</title>
    <style>body{{font:17px/1.6 system-ui,sans-serif;background:#faf6fd;color:#321d40;max-width:900px;margin:35px auto;padding:0 20px}}a{{color:#70267b}}dt{{margin-top:18px;font-weight:bold}}dd{{margin:4px 0;padding:12px;background:white;border:1px solid #ded0e8;border-radius:10px;white-space:pre-wrap;overflow-wrap:anywhere}}</style>
    <a href="/admin">← 응답 목록</a><h1>{student} 학생의 전체 답변</h1>
    <p>후배 공유 {consent}</p><dl>{"".join(answers)}</dl>"""


def admin_page(records):
    cards = []
    for record in records:
        title = html.escape(record["student_id"] + " " + record["name"])
        consent = "동의" if record["consent"] == "yes" else "미동의"
        link = "/admin/response/" + urllib.parse.quote(record["request_id"], safe="")
        cards.append(f'<article data-student="{title}"><strong>{title}</strong> · 만족도 {record["score"]}점 · 후배 공유 {consent}　<a href="{link}">전체 답변 보기</a></article>')
    return f"""<!doctype html><html lang="ko"><meta charset="utf-8">
    <meta name="viewport" content="width=device-width, initial-scale=1"><title>수학 설문 응답</title>
    <style>body{{font:17px/1.6 system-ui,sans-serif;background:#faf6fd;color:#321d40;max-width:960px;margin:35px auto;padding:0 20px}}a,button{{color:#70267b}}input,select,button{{font:inherit}}article,header{{background:white;border:1px solid #ded0e8;border-radius:12px;padding:15px;margin:12px 0}}form{{display:inline}}</style>
    <header><h1>3학년 2학기 수학 수업 설문 응답</h1><p>전체 {len(records)}건</p>
    <a href="/admin/export.xlsx">문항별 엑셀 받기</a>　
    <form method="post" action="/auth/logout"><button>로그아웃</button></form></header>
    <label>반 <select id="class"><option value="">전체 반</option>
    {"".join(f'<option value="30{i}">{i}반</option>' for i in range(1,6))}</select></label>
    <label>검색 <input id="search" placeholder="학번 또는 이름"></label>
    {"".join(cards) or "<p>아직 제출된 응답이 없습니다.</p>"}
    <script>
    const room=document.getElementById('class'), search=document.getElementById('search');
    function filter(){{document.querySelectorAll('[data-student]').forEach(row=>{{const value=row.dataset.student;row.hidden=!value.startsWith(room.value)||!value.includes(search.value.trim());}})}}
    room.onchange=filter;search.oninput=filter;
    </script>"""


def cookie(name, value, age):
    secure = "; Secure" if ORIGIN.startswith("https://") else ""
    return f"{name}={value}; Path=/; HttpOnly; SameSite=Lax; Max-Age={age}{secure}"


class Handler(BaseHTTPRequestHandler):
    def reply(self, status, body=b"", mime="text/plain; charset=utf-8", headers=()):
        if isinstance(body, str):
            body = body.encode()
        self.send_response(status)
        self.send_header("Content-Type", mime)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.send_header("X-Content-Type-Options", "nosniff")
        self.send_header("X-Frame-Options", "DENY")
        self.send_header("Referrer-Policy", "no-referrer")
        for key, value in headers:
            self.send_header(key, value)
        self.end_headers()
        self.wfile.write(body)

    def redirect(self, target, cookies=()):
        self.reply(303, headers=[("Location", target), *[("Set-Cookie", value) for value in cookies]])

    def read_cookie(self, key):
        value = SimpleCookie(self.headers.get("Cookie", "")).get(key)
        return value.value if value else ""

    def is_teacher(self):
        token = self.read_cookie("teacher_session")
        with closing(connect()) as db:
            return bool(token and db.execute("SELECT 1 FROM sessions WHERE token=? AND expires>?", (token, int(time.time()))).fetchone())

    def do_GET(self):
        route = urllib.parse.urlsplit(self.path)
        if route.path == "/":
            self.reply(200, (ROOT / "index.html").read_bytes(), "text/html; charset=utf-8")
        elif route.path == "/admin":
            if self.is_teacher():
                self.reply(200, admin_page(results()), "text/html; charset=utf-8")
            else:
                self.reply(200, '<meta charset="utf-8"><h1>교사 관리자</h1><a href="/auth/login">학교 Google 계정으로 로그인</a>', "text/html; charset=utf-8")
        elif route.path.startswith("/admin/response/"):
            if not self.is_teacher():
                self.reply(403, "선생님 계정으로 로그인해 주세요.")
                return
            request_id = urllib.parse.unquote(route.path.removeprefix("/admin/response/"))
            with closing(connect()) as db:
                row = db.execute("SELECT payload FROM responses WHERE request_id=?", (request_id,)).fetchone()
            if row is None:
                self.reply(404, "응답을 찾을 수 없습니다.")
                return
            self.reply(200, response_detail(json.loads(row[0])), "text/html; charset=utf-8")
        elif route.path == "/admin/export.xlsx":
            if not self.is_teacher():
                self.reply(403, "선생님 계정으로 로그인해 주세요.")
                return
            self.reply(200, xlsx(results()), "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                       [("Content-Disposition", 'attachment; filename="math-survey-answers.xlsx"')])
        elif route.path == "/auth/login":
            if not all((CLIENT, SECRET, TEACHER)):
                self.reply(503, "학교 계정 로그인이 아직 설정되지 않았습니다.")
                return
            state = secrets.token_urlsafe(32)
            query = urllib.parse.urlencode({"client_id": CLIENT, "redirect_uri": REDIRECT, "response_type": "code",
                                            "scope": "openid email", "state": state, "prompt": "select_account"})
            self.redirect("https://accounts.google.com/o/oauth2/v2/auth?" + query, [cookie("login_state", state, 600)])
        elif route.path == "/auth/callback":
            self.login_callback(urllib.parse.parse_qs(route.query))
        else:
            self.reply(404, "페이지를 찾을 수 없습니다.")

    def login_callback(self, query):
        state = query.get("state", [""])[0]
        expected = self.read_cookie("login_state")
        code = query.get("code", [""])[0]
        if not all((CLIENT, SECRET, TEACHER, code, state, expected)) or not hmac.compare_digest(state.encode(), expected.encode()):
            self.reply(400, "로그인을 다시 시작해 주세요.")
            return
        try:
            data = urllib.parse.urlencode({"code": code, "client_id": CLIENT, "client_secret": SECRET,
                                           "redirect_uri": REDIRECT, "grant_type": "authorization_code"}).encode()
            with urllib.request.urlopen("https://oauth2.googleapis.com/token", data=data, timeout=10) as response:
                access_token = json.load(response)["access_token"]
            request = urllib.request.Request("https://openidconnect.googleapis.com/v1/userinfo",
                                             headers={"Authorization": "Bearer " + access_token})
            with urllib.request.urlopen(request, timeout=10) as response:
                profile = json.load(response)
        except (OSError, ValueError, KeyError):
            self.reply(502, "학교 계정 로그인에 실패했습니다. 다시 시도해 주세요.")
            return
        if profile.get("email_verified") is not True or profile.get("email", "").lower() != TEACHER:
            self.reply(403, "등록된 선생님 계정만 사용할 수 있습니다.")
            return
        token = secrets.token_urlsafe(32)
        now = int(time.time())
        with closing(connect()) as db, db:
            db.execute("DELETE FROM sessions WHERE expires<=?", (now,))
            db.execute("INSERT INTO sessions VALUES (?, ?)", (token, now + 14400))
        self.redirect("/admin", [cookie("teacher_session", token, 14400), cookie("login_state", "", 0)])

    def do_POST(self):
        if self.headers.get("Origin") not in (None, ORIGIN) or self.headers.get("Sec-Fetch-Site") == "cross-site":
            self.reply(403, "이 요청은 허용되지 않습니다.")
            return
        if self.path == "/auth/logout":
            with closing(connect()) as db, db:
                db.execute("DELETE FROM sessions WHERE token=?", (self.read_cookie("teacher_session"),))
            self.redirect("/admin", [cookie("teacher_session", "", 0)])
            return
        if self.path != "/api/responses":
            self.reply(404, "페이지를 찾을 수 없습니다.")
            return
        try:
            length = int(self.headers.get("Content-Length", 0))
            if not 0 < length <= 384000 or self.headers.get_content_type() != "application/json":
                raise ValueError("제출 형식을 확인해 주세요.")
            record = validate(json.loads(self.rfile.read(length)))
            payload = json.dumps(record, ensure_ascii=True)
            with closing(connect()) as db, db:
                db.execute("INSERT OR IGNORE INTO responses VALUES (?, ?, ?, ?)",
                           (record["request_id"], record["student_id"], record["name"], payload))
                stored = db.execute("SELECT payload FROM responses WHERE request_id=?", (record["request_id"],)).fetchone()[0]
            if stored != payload:
                self.json_reply(409, {"error": "이미 제출된 응답입니다."})
                return
        except (ValueError, UnicodeError):
            self.json_reply(400, {"error": "학번, 필수 답변과 글자 수를 확인해 주세요."})
            return
        except sqlite3.Error:
            self.json_reply(503, {"error": "응답을 저장하지 못했습니다. 다시 시도해 주세요."})
            return
        self.json_reply(200, {"ok": True})

    def json_reply(self, status, body):
        self.reply(status, json.dumps(body), "application/json; charset=utf-8")

    def log_request(self, code="-", size="-"):
        if not self.path.startswith("/auth/callback"):
            super().log_request(code, size)


if __name__ == "__main__":
    initialize()
    host = os.environ.get("SURVEY_HOST", "127.0.0.1")
    port = int(os.environ.get("SURVEY_PORT", "8000"))
    print(f"Survey listening on {host}:{port}", flush=True)
    ThreadingHTTPServer((host, port), Handler).serve_forever()
