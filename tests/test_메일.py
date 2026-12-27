import base64
import importlib.util
import json
from pathlib import Path

import pytest
from openpyxl import load_workbook

from test_취합 import 규칙쓰기, 좋은행, 파일쓰기

뿌리 = Path(__file__).resolve().parent.parent
틀 = importlib.util.spec_from_file_location("서비스", 뿌리 / "메일" / "서비스.py")
s = importlib.util.module_from_spec(틀)
틀.loader.exec_module(s)


class 가짜함:
    def __init__(self):
        self.초안들, self.받은, self.고장 = [], [], False

    def 초안넣기(self, 메일):
        if self.고장:
            raise OSError("연결 끊김")
        self.초안들.append(메일)

    def 읽기(self, 편지함):
        return self.받은 if 편지함 == "INBOX" else self.초안들


@pytest.fixture
def 서버(tmp_path):
    규칙쓰기(tmp_path / "비품")
    return s.연결서버(tmp_path, 가짜함(), "manager@example.test")


번호 = iter(range(10000))


def 엑셀(tmp_path, 행들):
    방 = tmp_path / "작업아님" / "만들기"   # 서버는 바로 아래 폴더만 작업으로 본다
    방.mkdir(parents=True, exist_ok=True)
    규칙쓰기(방)
    파일쓰기(방, "x.xlsx", 행들)
    return (방 / "받은파일" / "x.xlsx").read_bytes()


def 메일(이름, 내용=b"x", 보낸이="kim@example.test", 제목="[비품] 제출", 번=None):
    첨부 = [{"name": 이름, "data": base64.b64encode(내용).decode()}] if 이름 else []
    return {"message_id": 번 or f"<{next(번호)}>", "from": 보낸이, "subject": 제목, "attachments": 첨부}


def 끝까지(서버):
    답 = 서버.취합()
    for d in 답["drafts"] + [x for t in 답["tasks"] for x in t["drafts"]]:
        서버.초안(d["id"])
    return 답


나쁜행 = ["홍가상", "3개", *좋은행[2:]]


def test_접수하고_보낸사람에게_초안을_만든다(서버, tmp_path):
    서버.받기(메일("가팀.xlsx", 엑셀(tmp_path, [나쁜행]), 제목="RE: [비품] 가팀 제출"))
    끝까지(서버)
    요청, 요약 = 서버.함.초안들
    assert 요청["To"] == "kim@example.test" and "수량을 숫자로 읽을 수 없습니다" in 요청.get_content()
    assert 요약["To"] == "manager@example.test" and "나팀" in 요약.get_body(("plain",)).get_content()
    assert [a.get_filename() for a in 요약.iter_attachments()] == ["취합결과.xlsx"]


def test_바뀐게_없으면_초안이_늘지_않고_고치면_요청이_사라진다(서버, tmp_path):
    서버.받기(메일("가팀.xlsx", 엑셀(tmp_path, [나쁜행])))
    끝까지(서버)
    assert 끝까지(서버)["tasks"] == [] and len(서버.함.초안들) == 2
    서버.받기(메일("가팀.xlsx", 엑셀(tmp_path, [좋은행])))
    끝까지(서버)
    assert [m["Subject"] for m in 서버.함.초안들[2:]] == ["[비품] 취합 결과"]
    assert "보내면 안 되는 파일: 가팀.xlsx" in 서버.함.초안들[2].get_body(("plain",)).get_content()
    assert len(list((tmp_path / "비품" / "지난파일").iterdir())) == 1


def test_다른_사람의_같은_이름은_덮어쓰지_않는다(서버, tmp_path):
    a, b = 엑셀(tmp_path, [좋은행]), 엑셀(tmp_path, [나쁜행])
    서버.받기(메일("가팀.xlsx", a))
    assert 서버.받기(메일("가팀.xlsx", b, "lee@example.test"))["files"] == ["가팀 (2).xlsx"]
    assert 서버.받기(메일("가팀.xlsx", a, "lee@example.test"))["files"] == ["가팀 (2).xlsx"]
    끝까지(서버)
    assert {m["To"] for m in 서버.함.초안들} == {"kim@example.test", "lee@example.test", "manager@example.test"}


def test_제출메일이_아니면_아무것도_하지_않는다(서버):
    for 제목 in ("점심 드실 분", "[광고] 할인"):
        assert 서버.받기(메일("가팀.xlsx", 제목=제목))["result"] == "제출 메일이 아님"
    assert not list((서버.작업들 / "비품" / "받은파일").iterdir()) and not 서버.기록["대기초안"]


@pytest.mark.parametrize("이름", [None, "사진.png"])
def test_엑셀이_없으면_다시_보내달라는_초안(서버, 이름):
    답 = 서버.받기(메일(이름))
    서버.초안(답["drafts"][0]["id"])
    assert "엑셀 파일이 없어" in 서버.함.초안들[0].get_content()


def test_같은_메일은_한번만(서버):
    서버.받기(메일("가팀.xlsx", 번="<같음>"))
    assert 서버.받기(메일("나팀.xlsx", 번="<같음>"))["result"] == "이미 처리함"


@pytest.mark.parametrize("이름", ["../../밖.xlsx", "..\\..\\밖.xlsx", "/tmp/밖.xlsx"])
def test_작업폴더_밖에는_저장하지_않는다(서버, 이름):
    assert 서버.받기(메일(이름))["files"] == ["밖.xlsx"]
    assert [p.parent.name for p in 서버.작업들.rglob("밖.xlsx")] == ["받은파일"]


def test_초안이_실패하면_다음에_남은_것부터_넣고_두번_넣지_않는다(서버, tmp_path):
    서버.받기(메일("가팀.xlsx", 엑셀(tmp_path, [나쁜행])))
    첫째, 둘째 = 서버.취합()["tasks"][0]["drafts"]
    서버.초안(첫째["id"])
    서버.함.고장 = True
    with pytest.raises(OSError):
        서버.초안(둘째["id"])
    새서버 = s.연결서버(서버.작업들, 가짜함(), "manager@example.test")   # 껐다 켜도 이어진다
    assert 새서버.취합()["drafts"] == [둘째]
    assert 새서버.초안(첫째["id"])["result"] == "이미 넣음"


def test_규칙이_잘못된_작업이_있어도_나머지는_취합한다(서버, tmp_path):
    규칙쓰기(tmp_path / "가나", 열=[("이름", "", "문자", "")])
    서버.받기(메일("가팀.xlsx", 엑셀(tmp_path, [좋은행])))
    서버.받기(메일("가팀.xlsx", 엑셀(tmp_path, [좋은행]), 제목="[가나]"))
    끝까지(서버)
    assert {m["Subject"] for m in 서버.함.초안들} == {"[가나] 취합하지 못했습니다", "[비품] 취합 결과"}


def test_직접_넣은_파일과_놓친_메일은_요약에_적는다(서버, tmp_path):
    파일쓰기(tmp_path / "비품", "가팀.xlsx", [나쁜행])
    놓침 = s.EmailMessage()
    놓침["From"], 놓침["Subject"], 놓침["Message-ID"] = "park@example.test", "[비품] 나팀", "<놓침>"
    서버.함.받은 = [놓침]
    끝까지(서버)
    요약, 알림 = sorted(서버.함.초안들, key=lambda m: "처리하지" in m["Subject"])
    assert "보낸 주소를 몰라" in 요약.get_body(("plain",)).get_content()
    assert 알림["Subject"] == "처리하지 못한 제출 메일 1통" and "park@example.test" in 알림.get_content()
    끝까지(서버)
    assert len(서버.함.초안들) == 2


def test_보류하면_요청은_없고_다음에_다시_판단한다(서버, tmp_path):
    서버.받기(메일("가팀.xlsx", 엑셀(tmp_path, [나쁜행])))
    일 = 서버.취합()["tasks"][0]
    assert (일["status"], 일["ratio"], 일["to_check"]) == ("ok", 100.0, 1)
    ids = [d["id"] for d in 서버.보류({"task": "비품", "ratio": 100, "limit": 50})["drafts"]]
    assert ids == ["비품/요약", "비품/보류"]
    for i in ids:
        서버.초안(i)
    assert [d["id"] for d in 서버.취합()["tasks"][0]["drafts"]] == ["비품/요청/가팀.xlsx"]   # 기준을 올렸다면 여기서 나간다


def test_미제출_알림은_때마다_한번이고_내면_멈춘다(서버, tmp_path):
    마감 = s.dt.date(2026, 12, 28)
    규칙쓰기(tmp_path / "비품", 제출처=[("가팀", "김담당", "ga@example.test", 마감), ("나팀", "", "", 마감), ("다팀", "", "da@example.test", None)])

    def 돌림(날):
        답 = 서버.미제출알림({"days_before": 1}, s.dt.date(2026, 12, 날))["drafts"]
        for d in 답:
            서버.초안(d["id"])
        return len(답)
    assert [돌림(d) for d in (26, 27, 27, 28, 29, 30)] == [0, 1, 0, 1, 1, 0]
    assert {m["To"] for m in 서버.함.초안들} == {"ga@example.test"}
    서버.받기(메일("가팀.xlsx", 엑셀(tmp_path, [좋은행])))
    assert 돌림(31) == 0


def test_알림은_담당자에게_한번만(서버):
    d = {"key": "오류/1", "subject": "멈춤\n둘째 줄", "body": "이유"}
    서버.초안(서버.알림(d)["drafts"][0]["id"])
    assert 서버.알림(d)["drafts"] == [] and 서버.함.초안들[0]["To"] == "manager@example.test"


def 이력(번, 확인, 상태="ok"):
    return {"id": 번, "task": "비품", "status": 상태, "files": 1, "rows": 10, "passed": 10 - 확인, "to_check": 확인, "unread": 0,
            "missing": 1, "ratio": 확인 * 10, "createdAt": f"2026-12-26T0{번}:00:00.000Z"}


def test_대시보드_상태는_지금_폴더를_따른다(서버, tmp_path):
    규칙쓰기(tmp_path / "비품", 제출처=[("가팀", "김담당"), ("나팀", "<b>")])

    def 상태(*이력들):
        return 서버.현황(이력들)[0]["상태"]
    assert 상태() == "제출 기다림"
    서버.받기(메일("가팀.xlsx", 엑셀(tmp_path, [나쁜행])))
    assert 상태() == "취합 전"
    서버.취합()
    assert 상태(이력(1, 1)) == "확인할 행 있음" and 상태(이력(1, 0)) == "제출 기다림"
    서버.보류({"task": "비품", "ratio": 100, "limit": 50})
    assert 상태(이력(1, 1)) == "요청 보류"
    서버.취합()
    일 = 서버.현황([이력(2, 3), 이력(1, 8), 이력(3, 0, "rule_error")])[0]
    assert 일["마지막"]["to_check"] == 3 and 일["안낸곳"] == [("나팀", "<b>", None)]   # 순서가 섞여 와도 마지막으로 된 취합을 쓴다
    규칙쓰기(tmp_path / "비품", 제출처=[("가팀", ""), ("가팀", "")])
    assert 상태(이력(1, 1)) == "규칙 오류"


def test_대시보드_그림은_멈춘_회차에서_끊기고_글자를_안전하게_쓴다(서버, tmp_path):
    규칙쓰기(tmp_path / "비품", 제출처=[("나팀", "<b>")])
    그리기 = lambda *r: s.대시보드.그리기(서버.현황(r), False, s.dt.datetime(2026, 12, 26))
    화면 = 그리기(이력(1, 8), 이력(2, 5), 이력(3, 0, "rule_error"), 이력(4, 2))
    assert 화면.count("stroke-width=2 stroke-linecap") == 1 and 화면.count("class=점 ") == 3
    assert "나팀 (&lt;b&gt;)" in 화면 and "규칙 오류로 취합하지 못함" in 화면
    assert "두 번 이상 취합하면" in 그리기(이력(1, 8))


def test_n8n이_꺼져도_대시보드는_열린다(서버, tmp_path):
    서버.받기(메일("가팀.xlsx", 엑셀(tmp_path, [나쁜행])))
    서버.취합()
    화면 = 서버.현황화면("http://127.0.0.1:9/history")
    assert "이력을 읽지 못했습니다" in 화면 and 화면.count("<b>모름</b>") == 2 and "결과 모름" in 화면


def test_보내는_기능이_없다():
    assert "smtplib" not in (뿌리 / "메일" / "서비스.py").read_text(encoding="utf-8")
    for f in (뿌리 / "메일" / "흐름").glob("*.json"):
        노드들 = [n["type"].lower() for w in [json.loads(f.read_text(encoding="utf-8"))] for n in (w["nodes"] if isinstance(w, dict) else [])]
        assert not any("send" in t or "gmail" in t for t in 노드들)


def test_내역_없음만_있는_파일은_요청_없이_끝난다(서버, tmp_path):
    서버.받기(메일("가팀.xlsx", 엑셀(tmp_path, [["홍가상", "집행내역 없음", None, None, None, None]])))
    일, = 끝까지(서버)["tasks"]
    assert (일["status"], 일["rows"], 일["to_check"], 일["ratio"]) == ("ok", 0, 0, 0)
    assert [m["To"] for m in 서버.함.초안들] == ["manager@example.test"]


def test_맞는_시트가_없는_선택_규칙을_요약에_적는다(서버, tmp_path):
    경로 = tmp_path / "비품" / "규칙.xlsx"
    wb = load_workbook(경로)
    wb.create_sheet("시트 선택").append(["동작", "이름"])
    wb["시트 선택"].append(["제외", "작성예시"])
    wb.save(경로)
    서버.받기(메일("가팀.xlsx", 엑셀(tmp_path, [좋은행])))
    끝까지(서버)
    assert "'작성예시'에 맞는 시트가 받은 파일에 없습니다" in 서버.함.초안들[-1].get_body(("plain",)).get_content()
