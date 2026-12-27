"""메일 첨부파일을 작업 폴더에 넣고, 취합한 뒤, 요청 메일을 임시보관함에 초안으로 넣는 작은 서버.

n8n이 부르는 주소
    POST /receive  메일 한 통을 받는다        {message_id, from, subject, attachments: [{name, data}]}
    POST /merge    바뀐 작업을 모두 취합한다   → {tasks: [{task, status, ratio, drafts}], drafts: [지난번에 못 넣은 것]}
    POST /hold     한 작업의 요청 초안을 보류한다  {task, ratio, limit}
    POST /remind   미제출 알림 초안을 준비한다  {days_before}
    POST /notice   담당자에게 알릴 초안을 준비한다  {key, subject, body}
    POST /draft    초안 하나를 임시보관함에 넣는다  {id}
사람이 보는 주소
    GET  /           메일함과 임시보관함
    GET  /dashboard  작업별 취합 현황

메일을 보내는 코드는 없다. 자세한 동작은 docs/spec-메일연결.md에 있다.
"""
import base64
import datetime as dt
import email
import email.policy
import hashlib
import html
import imaplib
import json
import os
import re
import sys
import threading
import unicodedata
import urllib.request
from email.message import EmailMessage
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
sys.path.insert(0, str(Path(__file__).resolve().parent))
import 대시보드
import 취합 as 취합기

최대크기 = 40 * 1024 * 1024


class 메일함:
    def __init__(self, 서버, 포트, 아이디, 비밀번호):
        self.접속값 = (서버, 포트, 아이디, 비밀번호)

    def _접속(self):
        서버, 포트, 아이디, 비밀번호 = self.접속값
        연결 = imaplib.IMAP4(서버, 포트, timeout=15)
        연결.login(아이디, 비밀번호)
        return 연결

    def 초안넣기(self, 메일: EmailMessage):
        with self._접속() as 연결:
            연결.create("Drafts")   # 이미 있으면 서버가 거절하고 넘어간다
            상태, 답 = 연결.append("Drafts", r"(\Draft)", None, 메일.as_bytes(policy=email.policy.SMTP))
            if 상태 != "OK":
                raise RuntimeError(f"초안을 넣지 못했습니다: {답}")

    def 읽기(self, 편지함) -> list:
        with self._접속() as 연결:
            if 연결.select(편지함, readonly=True)[0] != "OK":
                return []
            번호들 = 연결.search(None, "ALL")[1][0].split()
            if not 번호들:
                return []
            받은 = 연결.fetch(b",".join(번호들), "(BODY.PEEK[])")[1]
            return [email.message_from_bytes(x[1], policy=email.policy.default) for x in 받은 if isinstance(x, tuple)]


class 연결서버:
    def __init__(self, 작업들: Path, 함, 담당자주소: str):
        self.작업들, self.함, self.담당자주소 = 작업들, 함, 담당자주소
        self.기록경로 = 작업들 / "메일기록.json"
        self.잠금 = threading.Lock()   # 접수와 취합이 겹치지 않게 한다
        self.기록 = {"처리한메일": [], "보낸사람": {}, "취합한상태": {}, "대기초안": {}, "넣은초안": {}}
        if self.기록경로.exists():
            self.기록.update(json.loads(self.기록경로.read_text(encoding="utf-8")))

    def 기록저장(self):
        임시 = self.기록경로.with_suffix(".tmp")
        임시.write_text(json.dumps(self.기록, ensure_ascii=False, indent=1), encoding="utf-8")
        임시.replace(self.기록경로)

    def 작업폴더들(self) -> dict:
        return {unicodedata.normalize("NFC", p.parent.name): p.parent for p in sorted(self.작업들.glob("*/규칙.xlsx"))}

    def 초안대기(self, 열쇠, 받는사람, 제목, 본문, 첨부=None):
        """지난 초안과 내용이 같으면 만들지 않는다."""
        지문 = hashlib.sha256(f"{받는사람}\n{본문}".encode()).hexdigest()
        if self.기록["넣은초안"].get(열쇠) == 지문:
            self.기록["대기초안"].pop(열쇠, None)
            return
        self.기록["대기초안"][열쇠] = {"to": 받는사람, "subject": 제목, "body": 본문, "file": 첨부, "지문": 지문}

    # ── 접수 ──

    def 받기(self, 메일: dict) -> dict:
        번호 = 메일.get("message_id") or hashlib.sha256(json.dumps(메일, sort_keys=True).encode()).hexdigest()
        if 번호 in self.기록["처리한메일"]:
            return {"status": "ignored", "result": "이미 처리함", "drafts": []}
        제목, 보낸이 = unicodedata.normalize("NFC", 메일.get("subject") or ""), (메일.get("from") or "").strip().lower()
        폴더들 = self.작업폴더들()
        작업 = next((t for t in re.findall(r"\[([^\[\]]+)\]", 제목) if t in 폴더들), None)
        답 = {"status": "ignored", "result": "제출 메일이 아님", "drafts": []}
        if 작업:
            저장한것 = [self.파일저장(작업, 폴더들[작업], 보낸이, a["name"], base64.b64decode(a["data"]))
                     for a in 메일.get("attachments", []) if self.엑셀이름(a.get("name"))]
            답 = {"status": "saved", "result": "저장함", "task": 작업, "from": 보낸이, "files": 저장한것, "drafts": []}
            if not 저장한것:
                열쇠 = f"{작업}/첨부없음/{번호}"
                self.초안대기(열쇠, 보낸이, f"[{작업}] 엑셀 파일을 다시 보내 주세요",
                          "보내 주신 메일에 엑셀 파일이 없어 접수하지 못했습니다.\n.xlsx 파일을 붙여 다시 보내 주세요.\n")
                답 = {"status": "no_excel", "result": "엑셀 첨부 없음", "task": 작업, "files": [], "drafts": [{"id": 열쇠}]}
        self.기록["처리한메일"].append(번호)
        self.기록저장()
        return 답

    @staticmethod
    def 엑셀이름(이름):
        """경로를 떼고 이름만 남긴다. 엑셀이 아니면 None."""
        이름 = re.sub(r"[\x00-\x1f]", "", re.split(r"[/\\]", unicodedata.normalize("NFC", 이름 or ""))[-1]).strip()
        return 이름 if 이름.lower().endswith((".xlsx", ".xls")) and not 이름.startswith((".", "~$")) else None

    def 파일저장(self, 작업, 폴더: Path, 보낸이, 이름, 내용: bytes) -> str:
        받은 = 폴더 / "받은파일"
        받은.mkdir(exist_ok=True)
        보낸사람 = self.기록["보낸사람"].setdefault(작업, {})
        원래 = Path(self.엑셀이름(이름))
        후보, n = 원래.name, 2
        while (받은 / 후보).exists() and 보낸사람.get(후보) != 보낸이:   # 다른 사람의 파일은 덮어쓰지 않는다
            후보, n = f"{원래.stem} ({n}){원래.suffix}", n + 1
        자리 = 받은 / 후보
        if 자리.exists() and 자리.read_bytes() != 내용:
            지난 = 폴더 / "지난파일"
            지난.mkdir(exist_ok=True)
            자리.replace(지난 / f"{dt.datetime.now():%Y%m%d_%H%M%S_%f}_{후보}")
        자리.write_bytes(내용)
        보낸사람[후보] = 보낸이
        return 후보

    # ── 취합 ──

    def 상태지문(self, 폴더: Path) -> str:
        h = hashlib.sha256((폴더 / "규칙.xlsx").read_bytes())
        for f in 취합기.받은파일목록(폴더 / "받은파일"):
            h.update(f.name.encode() + hashlib.sha256(f.read_bytes()).digest())
        return h.hexdigest()

    def 취합(self) -> dict:
        한일, 놓친메일 = [], self.놓친메일()
        for 작업, 폴더 in self.작업폴더들().items():
            (폴더 / "받은파일").mkdir(exist_ok=True)
            지금 = self.상태지문(폴더)
            if self.기록["취합한상태"].get(작업) == 지금 or not 취합기.받은파일목록(폴더 / "받은파일"):
                continue
            try:
                결과, 수, 요청, 파일들 = 취합기.취합(폴더)
            except 취합기.안내오류 as e:
                self.초안대기(f"{작업}/요약", self.담당자주소, f"[{작업}] 취합하지 못했습니다", f"{e}\n")
                한일.append({"task": 작업, "status": "rule_error", "files": 0, "rows": 0, "passed": 0, "to_check": 0,
                            "unread": 0, "missing": 0, "ratio": 0})
            else:
                self.요청초안들(작업, 요청, 파일들, 결과, 수)
                한일.append({"task": 작업, "status": "ok", "files": 수["파일"], "rows": 수["읽은 행"], "passed": 수["통과"],
                            "to_check": 수["확인 필요"], "unread": 수["읽지 못한 파일"], "missing": 수["미제출"],
                            "ratio": round(100 * 수["확인 필요"] / 수["읽은 행"], 1) if 수["읽은 행"] else 0})
            self.기록["취합한상태"][작업] = 지금
        if 놓친메일:
            self.초안대기("놓친메일", self.담당자주소, f"처리하지 못한 제출 메일 {len(놓친메일)}통",
                      "첨부파일을 저장하지 못한 메일입니다. n8n에서 실패한 실행을 다시 돌리거나, 파일을 받은파일 폴더에 직접 넣어 주세요.\n\n- "
                      + "\n- ".join(놓친메일) + "\n")
        self.기록저장()
        for t in 한일:
            t["drafts"] = self.대기목록(t["task"] + "/")
        지금것 = tuple(t["task"] + "/" for t in 한일)
        return {"tasks": 한일, "missed_mails": len(놓친메일),
                "drafts": [d for d in self.대기목록() if not (지금것 and d["id"].startswith(지금것))]}

    def 대기목록(self, 앞="") -> list:
        return [{"id": k} for k in self.기록["대기초안"] if k.startswith(앞)]

    def 보류(self, d: dict) -> dict:
        """확인할 행이 너무 많으면 규칙이 틀렸을 수 있다. 요청 대신 담당자에게 먼저 알린다."""
        작업 = d["task"]
        for x in self.대기목록(f"{작업}/요청/"):
            del self.기록["대기초안"][x["id"]]
        self.기록["취합한상태"].pop(작업, None)   # 다음 실행 때 다시 판단한다
        self.초안대기(f"{작업}/보류", self.담당자주소, f"[{작업}] 요청 초안을 보류했습니다",
                  f"확인할 행이 {d['ratio']}%로 기준인 {d['limit']}% 이상이라 요청 초안을 만들지 않았습니다.\n"
                  "규칙.xlsx의 열 이름, 종류, 계산식이 맞는지, 같은 곳에서 파일을 두 번 내지 않았는지 먼저 봐 주세요.\n"
                  "둘 다 문제가 없고 실제로 틀린 행이 많다면 n8n의 '기준값' 노드에서 기준을 올리고 다시 취합하면 됩니다.\n")
        self.기록저장()
        return {"task": 작업, "drafts": self.대기목록(f"{작업}/")}

    @staticmethod
    def 낸곳(폴더: Path, 규) -> set:
        (폴더 / "받은파일").mkdir(exist_ok=True)
        파일들 = [취합기.파일결과(unicodedata.normalize("NFC", f.name)) for f in 취합기.받은파일목록(폴더 / "받은파일")]
        취합기.제출처찾기(파일들, 규)
        return {f.제출처 for f in 파일들}

    def 미제출알림(self, d: dict, 오늘=None) -> dict:
        오늘, 만든것 = 오늘 or dt.date.today(), []
        for 작업, 폴더 in self.작업폴더들().items():
            try:
                규 = 취합기.규칙읽기(폴더 / "규칙.xlsx")
            except 취합기.안내오류:
                continue   # 규칙 문제는 취합할 때 알린다
            낸곳 = self.낸곳(폴더, 규)
            for 곳, (주소, 마감) in 규.연락.items():
                열쇠 = f"{작업}/미제출/{곳}"
                if 곳 in 낸곳:
                    self.기록["대기초안"].pop(열쇠, None)
                    self.기록["넣은초안"].pop(열쇠, None)
                elif 주소 and 마감 and (마감 - 오늘).days <= d["days_before"]:
                    때 = "까지입니다" if 마감 > 오늘 else "로 오늘까지입니다" if 마감 == 오늘 else "로 지났습니다"
                    인사 = f"{규.제출처[곳]} 님, " if 규.제출처[곳] else ""
                    self.초안대기(열쇠, 주소, f"[{작업}] {곳} 파일을 기다리고 있습니다",
                              f"{인사}{곳}의 {작업} 파일을 아직 받지 못했습니다.\n마감일은 {마감}{때}.\n"
                              f"메일 제목에 [{작업}]을 넣고, 파일 이름에 '{곳}'을 넣어 보내 주세요.\n")
                    만든것 += [x for x in self.대기목록(열쇠) if x["id"] == 열쇠]
        self.기록저장()
        return {"drafts": 만든것}

    def 알림(self, d: dict) -> dict:
        self.초안대기(d["key"], self.담당자주소, re.sub(r"\s+", " ", d["subject"]), d["body"])
        self.기록저장()
        return {"drafts": [x for x in self.대기목록(d["key"]) if x["id"] == d["key"]]}

    def 요청초안들(self, 작업, 요청, 파일들, 결과: Path, 수):
        보낸사람, 주소모름, 지난것 = self.기록["보낸사람"].get(작업, {}), [], []
        for f in 파일들:
            열쇠 = f"{작업}/요청/{f.이름}"
            if f.이름 not in 요청:   # 고쳐서 문제가 없어졌다
                self.기록["대기초안"].pop(열쇠, None)
                if self.기록["넣은초안"].pop(열쇠, None):
                    지난것.append(f.이름)
            elif f.이름 in 보낸사람:
                self.초안대기(열쇠, 보낸사람[f.이름], f"[{작업}] {f.이름} 확인 부탁드립니다", 요청[f.이름])
                if 열쇠 in self.기록["대기초안"] and 열쇠 in self.기록["넣은초안"]:
                    지난것.append(f.이름)
            else:
                주소모름.append(f.이름)
        규 = 취합기.규칙읽기(결과.parent.parent / "규칙.xlsx")
        낸곳 = {f.제출처 for f in 파일들}
        미제출 = [f"{곳}({담당})" if 담당 else 곳 for 곳, 담당 in 규.제출처.items() if 곳 not in 낸곳]
        줄들 = [f"{작업} 파일 {수['파일']}개를 취합했습니다.", "",
              f"통과한 행: {수['통과']:,}", f"확인할 행: {수['확인 필요']:,}", f"읽지 못한 파일: {수['읽지 못한 파일']}",
              f"아직 내지 않은 곳: {', '.join(미제출) or '없음'}"]
        if 주소모름:
            줄들.append(f"보낸 주소를 몰라 요청 초안을 만들지 못한 파일: {', '.join(주소모름)}")
        if 지난것:
            줄들.append(f"파일이 바뀌어 이전 요청 초안은 보내면 안 되는 파일: {', '.join(지난것)}")
        줄들 += [안내 for _, 안내 in 취합기.안맞는시트([시트 for f in 파일들 for 시트 in f.모든시트], 규)]
        self.초안대기(f"{작업}/요약", self.담당자주소, f"[{작업}] 취합 결과", "\n".join(줄들) + "\n",
                  str((결과 / "취합결과.xlsx").relative_to(self.작업들)))

    def 놓친메일(self) -> list:
        """메일함에는 있는데 접수 기록이 없는 제출 메일. 서버가 꺼져 있던 사이에 온 것이다."""
        폴더들 = self.작업폴더들()
        return [f"{m['From']} {m['Subject']}" for m in self.함.읽기("INBOX")
                if (m["Message-ID"] or "").strip() not in self.기록["처리한메일"]
                and any(t in 폴더들 for t in re.findall(r"\[([^\[\]]+)\]", unicodedata.normalize("NFC", m["Subject"] or "")))]

    # ── 초안 ──

    def 초안(self, 열쇠) -> dict:
        d = self.기록["대기초안"].get(열쇠)
        if not d:
            return {"id": 열쇠, "result": "이미 넣음"}
        메일 = EmailMessage()
        메일["From"], 메일["To"], 메일["Subject"] = self.담당자주소, d["to"], d["subject"]
        메일["Date"] = dt.datetime.now().astimezone()
        메일.set_content(d["body"])
        if d["file"]:
            경로 = self.작업들 / d["file"]
            메일.add_attachment(경로.read_bytes(), maintype="application", filename=경로.name,
                              subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        self.함.초안넣기(메일)
        self.기록["넣은초안"][열쇠] = d["지문"]
        del self.기록["대기초안"][열쇠]
        self.기록저장()
        return {"id": 열쇠, "result": "넣음", "to": d["to"]}

    def 현황(self, 이력) -> list:
        """대시보드에 보일 작업별 상태. 이력은 n8n의 '취합 이력' 표이고 나머지는 지금 폴더에서 읽는다."""
        이력 = [r | {"때": dt.datetime.fromisoformat(r["createdAt"]).astimezone()} for r in sorted(이력, key=lambda r: r["id"])]
        일들 = []
        for 작업, 폴더 in self.작업폴더들().items():
            내것 = [r for r in 이력 if r["task"] == 작업]
            마지막 = next((r for r in reversed(내것) if r["status"] == "ok"), None)
            초안들 = self.기록["넣은초안"].keys() | self.기록["대기초안"].keys()
            지난지문 = self.기록["취합한상태"].get(작업)
            안낸곳, 제출처수 = None, 0
            try:
                규 = 취합기.규칙읽기(폴더 / "규칙.xlsx")
            except 취합기.안내오류:
                상태 = "규칙 오류"
            else:
                낸곳 = self.낸곳(폴더, 규)
                안낸곳 = [(곳, 담당, 규.연락[곳][1]) for 곳, 담당 in 규.제출처.items() if 곳 not in 낸곳]
                제출처수 = len(규.제출처)
                if not 취합기.받은파일목록(폴더 / "받은파일"):
                    상태 = "제출 기다림"
                elif not 지난지문 and f"{작업}/보류" in 초안들:   # 보류하면 취합한상태를 지운다
                    상태 = "요청 보류"
                elif 지난지문 != self.상태지문(폴더):
                    상태 = "취합 전"
                elif not 마지막:
                    상태 = "결과 모름"
                elif 마지막["to_check"] or 마지막["unread"]:
                    상태 = "확인할 행 있음"
                else:
                    상태 = "제출 기다림" if 안낸곳 else "끝남"
            일들.append({"작업": 작업, "상태": 상태, "마지막": 마지막, "이력": 내것, "안낸곳": 안낸곳, "제출처수": 제출처수})
        return 일들

    def 현황화면(self, 이력주소) -> str:
        try:
            with urllib.request.urlopen(이력주소, timeout=5) as 답:
                이력, 오류 = [r for r in json.load(답) if r.get("id")], False
        except (OSError, ValueError) as e:
            print(f"취합 이력을 읽지 못함: {e}", file=sys.stderr, flush=True)
            이력, 오류 = [], True
        with self.잠금:
            일들 = self.현황(이력)
        return 대시보드.그리기(일들, 오류, dt.datetime.now())

    def 화면(self) -> str:
        칸 = []
        for 이름, 편지함 in (("임시보관함 (보내기 전 초안)", "Drafts"), ("받은 메일", "INBOX")):
            메일들 = self.함.읽기(편지함)[::-1]
            줄들 = []
            for m in 메일들:
                본문 = m.get_body(("plain",))
                첨부 = ", ".join(a.get_filename() or "" for a in m.iter_attachments())
                사람 = f"받는 사람 {m['To']}" if 편지함 == "Drafts" else f"보낸 사람 {m['From']}"
                줄들.append(f"<details><summary><b>{html.escape(str(m['Subject']))}</b><span>{html.escape(사람)}</span></summary>"
                          f"<pre>{html.escape(본문.get_content() if 본문 else '')}</pre>"
                          + (f"<p>첨부: {html.escape(첨부)}</p>" if 첨부 else "") + "</details>")
            칸.append(f"<h2>{이름} {len(메일들)}통</h2>{''.join(줄들) or '<p>비어 있습니다.</p>'}")
        return ("<!doctype html><html lang=ko><meta charset=utf-8><meta name=viewport content='width=device-width'><title>시험용 메일함</title>"
                "<style>body{font:16px/1.6 system-ui;max-width:860px;margin:32px auto;padding:0 20px;color:#1c2733}"
                "details{border-bottom:1px solid #d9e0e6;padding:10px 0}summary{cursor:pointer}summary span{display:block;color:#566573;font-size:14px}"
                "pre{white-space:pre-wrap;font:inherit;background:#f3f6f8;padding:14px;border-radius:6px}</style>"
                f"<h1>시험용 메일함</h1><p>이 컴퓨터 안에서만 도는 가짜 메일함입니다. 새로고침하면 최신 상태가 보입니다. <a href='/dashboard'>취합 현황 보기</a></p>{''.join(칸)}")


def 처리기(서버: 연결서버):
    class 요청처리(BaseHTTPRequestHandler):
        def 답하기(self, 코드, 내용: bytes, 종류):
            self.send_response(코드)
            self.send_header("Content-Type", 종류)
            self.send_header("Content-Length", str(len(내용)))
            self.end_headers()
            self.wfile.write(내용)

        def do_GET(self):
            if self.path == "/":
                self.답하기(200, 서버.화면().encode(), "text/html; charset=utf-8")
            elif self.path == "/dashboard":
                self.답하기(200, 서버.현황화면(os.environ["HISTORY_URL"]).encode(), "text/html; charset=utf-8")
            else:
                self.답하기(404, b"", "text/plain")

        def do_POST(self):
            길이 = int(self.headers.get("Content-Length") or 0)
            할일 = {"/receive": 서버.받기, "/merge": lambda _: 서버.취합(), "/draft": lambda d: 서버.초안(d["id"]),
                   "/hold": 서버.보류, "/remind": 서버.미제출알림, "/notice": 서버.알림}.get(self.path)
            if not 할일 or 길이 > 최대크기:
                return self.답하기(413 if 할일 else 404, b"{}", "application/json")
            try:
                with 서버.잠금:
                    코드, 답 = 200, 할일(json.loads(self.rfile.read(길이) or b"{}"))
            except Exception as e:   # n8n에 실패로 남아야 다시 실행할 수 있다
                코드, 답 = 500, {"error": f"{type(e).__name__}: {e}"}
                print(답["error"], file=sys.stderr, flush=True)
            self.답하기(코드, json.dumps(답, ensure_ascii=False).encode(), "application/json; charset=utf-8")

        def log_message(self, *_):
            pass
    return 요청처리


if __name__ == "__main__":
    e = os.environ
    함 = 메일함(e["IMAP_HOST"], int(e["IMAP_PORT"]), e["IMAP_USER"], e["IMAP_PASSWORD"])
    ThreadingHTTPServer(("0.0.0.0", 8090), 처리기(연결서버(Path(e["WORK_DIR"]), 함, e["MANAGER_ADDRESS"]))).serve_forever()
