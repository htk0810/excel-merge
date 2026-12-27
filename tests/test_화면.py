import http.client
import json
import re
import shutil
import threading
from http.server import ThreadingHTTPServer
from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook

import 취합 as m
import 화면
from test_취합 import 시트들쓰기, 좋은행, 둘째행, 제목, 파일쓰기

뿌리 = Path(__file__).resolve().parent.parent


@pytest.fixture
def 서버(tmp_path):
    return 화면.화면서버(tmp_path / "내작업")


@pytest.fixture
def 놓기(서버, tmp_path):
    """엑셀을 만들어 화면에 놓는다. 놓기(가팀=(줄들, 제목줄)) → {"대기": 번호}"""
    곳 = tmp_path / "보낸파일"
    (곳 / "받은파일").mkdir(parents=True)

    def 하기(**파일들):
        번호 = None
        for 이름, (줄들, 머리) in 파일들.items():
            파일쓰기(곳, f"{이름}.xlsx", 줄들, 제목줄=머리)
            번호 = 서버.올리기(번호, f"{이름}.xlsx", (곳 / "받은파일" / f"{이름}.xlsx").read_bytes())["대기"]
        return {"대기": 번호, "답": {}}
    return 하기


def 설정(제안, **바꿀것):
    return {"이름": "비품", "열": 제안["열"], "계산": [x["식"] for x in 제안["계산"]], "겹침": 제안["겹침"], **바꿀것}


셋 = [["가", 2, 1000, 2000, "2026-01-02", None], ["나", 3, 1000, 3000, "2026-01-03", "메모"], ["다", 4, 500, 2000, "2026-01-04", None]]


@pytest.fixture
def 첫취합(서버, 놓기):
    d = 놓기(비품_가팀=(셋, 제목))
    답 = 서버.진행({**d, "설정": 설정(서버.진행(d)["제안"])})
    assert 답["화면"] == "받기"
    return 답["결과"]


def 폴더상태(폴더):
    return {str(p.relative_to(폴더)): p.read_bytes() for p in sorted(폴더.rglob("*")) if p.is_file() and ".대기" not in p.parts}


# ── 처음 보는 양식 ──

def test_예시_파일로_처음부터_고친_파일까지(서버):
    d = {**서버.예시넣기({}), "새양식": True, "답": {}}
    제안 = 서버.진행(d)["제안"]
    assert 제안["이름"] == "비품" and 제안["겹침"] == ["품번"]
    assert [(c["이름"], c["종류"], c["필수"]) for c in 제안["열"]][2:] == [
        ("수량", "숫자", True), ("단가", "숫자", True), ("금액", "숫자", True), ("비고", "글자", False)]
    assert [x["식"] for x in 제안["계산"]] == [["수량", "×", "단가", "금액"]] and "4행 중 3행" in 제안["계산"][0]["근거"]
    assert not 서버.작업들()   # '이대로 합치기' 전에는 저장하지 않는다
    d["설정"] = 설정(제안)
    q = 서버.진행(d)
    assert (q["질문"]["종류"], q["질문"]["시트"], q["남음"]) == ("시트", "작성 예시", 2)
    d["답"][q["질문"]["키"]] = "빼기"
    q = 서버.진행(d)["질문"]
    assert (q["종류"], q["열"], q["추천"]) == ("같은뜻", "신청수량", "수량") and q["비교"]["파일"] == "비품_총무팀.xlsx"
    assert not 서버.작업들()   # 답하는 도중에도 저장하지 않는다
    d["답"][q["키"]] = {"열": "수량"}
    r = 서버.진행(d)["결과"]
    assert (r["전체"], r["고칠"]) == (5, 2) and [줄["칸"] for 줄 in r["행들"][:2]] == [[2], [4]]
    assert r["글"][0]["곳"] == "총무팀" and "20개" in r["글"][0]["내용"]
    규 = m.규칙읽기(서버.바탕 / "비품" / "규칙.xlsx")
    assert 규.별칭["신청수량"] == "수량" and 규.시트제외 == ["작성예시"] and 규.비교열 == ["품번"]

    r = 서버.진행({**서버.예시넣기({"고친": True}), "작업": "비품", "더하기": True})["결과"]
    assert r["고칠"] == 0 and r["소식"]["해결"] == 2 and r["행들"][0]["바뀜"] == [[2, "20개"]]
    assert "비고" in r["소식"]["목록"][0]
    assert [p.name for p in (서버.바탕 / "비품" / "지난파일").glob("*/*")] == ["비품_총무팀.xlsx"]
    assert 서버.홈({})["지난"][0]["작업"] == "비품" and 서버.결과보기({"작업": "비품"})["결과"] == r
    assert not list((서버.바탕 / ".대기").iterdir())   # 끝나면 사본을 남기지 않는다


@pytest.mark.parametrize("값들, 종류", [
    ([1, 2.5, "3,000", "4개"], "숫자"), (["001", "002"], "글자"), (["010-1234-5678"], "글자"), ([20260102, 20260103], "글자"),
    (["2026-01-02", "2026.1.3", "모름"], "날짜"), (["가", "나", 3], "글자"), ([None, ""], "글자"), (["2026-01-02(월)"], "날짜"),
])
def test_적힌_값으로_종류를_고른다(값들, 종류):
    assert 화면.종류고르기(값들) == 종류


def test_계산은_셋_이상_절반_넘게_맞을_때만_제안한다():
    줄 = lambda *v: dict(zip("abc", v))
    assert 화면.계산찾기([줄(2, 3, 6), 줄(4, 5, 20), 줄(7, 2, 14), 줄(3, 3, 1)], list("abc")) == [("a", "×", "b", "c")]
    assert 화면.계산찾기([줄(2, 3, 5), 줄(4, 5, 9), 줄(7, 2, 9)], list("abc")) == [("a", "+", "b", "c")]
    assert 화면.계산찾기([{"a": n, "c": n * 100000} for n in (2, 3, 4)], ["a", "c"]) == [("a", "×", 100000, "c")]
    assert 화면.계산찾기([줄(1, 5, 5), 줄(1, 6, 6), 줄(1, 7, 7)], list("abc")) == []   # 1을 곱한 것은 우연히 맞는다
    assert 화면.계산찾기([줄(2, 3, 6), 줄(4, 5, 20)], list("abc")) == []


def test_제목_줄을_다시_고르고_병합된_제목은_알린다(서버, tmp_path):
    wb = Workbook()
    for 줄 in (["받는 곳", "보내는 곳", "담당"], ["품명", "수량"], ["볼펜", 3]):
        wb.active.append(줄)
    wb.active.merge_cells("A1:A1")
    wb.save(tmp_path / "x.xlsx")
    d = {**서버.올리기("", "x.xlsx", (tmp_path / "x.xlsx").read_bytes()), "답": {}}
    assert [c["이름"] for c in 서버.진행(d)["제안"]["열"]] == ["받는 곳", "보내는 곳", "담당"]
    assert [c["이름"] for c in 서버.진행({**d, "제목줄": 2})["제안"]["열"]] == ["품명", "수량"]
    wb.active.merge_cells("B2:C2")
    wb.save(tmp_path / "y.xlsx")
    d = {**서버.올리기("", "y.xlsx", (tmp_path / "y.xlsx").read_bytes()), "답": {}, "제목줄": 2}
    assert "병합" in 서버.진행(d)["제안"]["막힘"]


@pytest.mark.parametrize("이름", ["", "가/나", ".숨김", "비 품", "끝.", "가" * 61])
def test_쓸_수_없는_취합_이름은_저장하지_않는다(서버, 놓기, 첫취합, 이름):
    d = {**놓기(다른=(셋, 제목)), "새양식": True}
    제안 = 서버.진행(d)["제안"]
    with pytest.raises(m.안내오류):
        서버.진행({**d, "설정": 설정(제안, 이름=이름)})
    assert list(서버.작업들()) == ["비품"]


# ── 두 번째부터 ──

def test_같은_양식은_묻지_않고_새_회차로_취합한다(서버, 놓기, 첫취합):
    답 = 서버.진행(놓기(비품_나팀=(셋[:2], 제목)))
    assert 답["화면"] == "받기" and 답["결과"]["전체"] == 2
    assert 답["결과"]["소식"] is None   # 지난 회차와 비교하지 않는다
    폴더 = 서버.바탕 / "비품"
    assert [p.name for p in (폴더 / "받은파일").iterdir()] == ["비품_나팀.xlsx"]
    assert [p.name for p in (폴더 / "지난파일").glob("*/*")] == ["비품_가팀.xlsx"]


def test_맞는_취합이_둘이면_묻는다(서버, 놓기, 첫취합):
    shutil.copytree(서버.바탕 / "비품", 서버.바탕 / "비품둘")
    d = 놓기(가=(셋, 제목))
    assert 서버.진행(d) == {"화면": "고르기", "후보": ["비품", "비품둘"]}
    assert 서버.진행({**d, "작업": "비품둘"})["결과"]["작업"] == "비품둘"


def test_모르는_칸은_새_칸으로_더하거나_고칠_곳에_남긴다(서버, 놓기, 첫취합):
    머리 = [*제목[:5], "색깔"]
    d = 놓기(가=([[*셋[0][:5], "빨강"]], 머리))
    q = 서버.진행(d)["질문"]
    assert (q["종류"], q["열"]) == ("어떤칸", "색깔") and "비고" in q["후보"]
    r = 서버.진행({**d, "답": {q["키"]: "모름"}})["결과"]
    assert r["고칠"] == 1 and "색깔" not in m.규칙읽기(서버.바탕 / "비품" / "규칙.xlsx").별칭
    d = 놓기(가=([[*셋[0][:5], "빨강"]], 머리))
    r = 서버.진행({**d, "답": {서버.진행(d)["질문"]["키"]: "새칸"}})["결과"]   # 모르겠다고 한 것은 다시 묻는다
    assert r["고칠"] == 0 and r["열"][-1]["이름"] == "색깔" and r["행들"][0]["값"][-1] == "빨강"


def test_답을_적용해_읽히게_된_파일의_칸도_묻는다(서버, 놓기):
    d = 놓기(가=(셋, 제목), 나=([["라", 2, 100, 200, "2026-01-05", None]], ["이름", "물건 수량", "물건 단가", "합산 금액", "쓴 날", "딴 말"]))
    d["설정"] = 설정(서버.진행(d)["제안"])
    r = 서버.진행(d)["결과"]
    assert r["못읽음"] == 1
    d = 놓기(다=([["라", 2, 100, 200, "2026-01-05", None]], ["이름", "수량", "단가", "금액", "쓴 날", "딴 말"]),
           라=([["마", 2, 100, 200, "2026-01-05", None]], ["이름", "수량", "물건 단가", "합산 금액", "쓴 날", "딴 말"]))
    물은것, 답 = [], {"화면": "묻기"}
    d["작업"] = "비품"
    while (답 := 서버.진행(d))["화면"] == "묻기":
        q = 답["질문"]
        물은것.append(q["열"])
        d["답"][q["키"]] = {"열": {"합산 금액": "금액", "쓴 날": "날짜", "딴 말": "비고", "물건 단가": "단가"}[q["열"]]}
    assert "물건 단가" in 물은것 and 답["결과"]["못읽음"] == 0 and 답["결과"]["고칠"] == 0


def test_일부_파일에_없는_필수_칸은_꼭_있어야_하는지_묻는다(서버, 놓기):
    d = 놓기(가=(셋, 제목), 나=([[x[0], *x[2:]] for x in 셋], [제목[0], *제목[2:]]))
    d["설정"] = 설정(서버.진행(d)["제안"], 겹침=[])
    q = 서버.진행(d)["질문"]
    assert (q["종류"], q["열"], q["파일수"], q["모두"]) == ("빠짐", "수량", 1, 2)
    assert 서버.진행({**d, "답": {q["키"]: "비움"}})["결과"]["고칠"] == 0


def test_고친_파일_이름이_달라도_물어보고_바꾼다(서버, 놓기, 첫취합):
    d = {**놓기(비품_가팀_수정본=(셋[:2], 제목)), "작업": "비품", "더하기": True}
    q = 서버.진행(d)["질문"]
    assert (q["종류"], q["옛"]) == ("수정본", "비품_가팀.xlsx")
    r = 서버.진행({**d, "답": {q["키"]: "네"}})["결과"]
    assert r["전체"] == 2 and any("빠졌습니다" in s for s in r["소식"]["목록"])
    d = {**놓기(비품_가팀_추가=([["라", 2, 100, 200, "2026-01-05", None]], 제목)), "작업": "비품", "더하기": True}
    assert 서버.진행({**d, "답": {서버.진행(d)["질문"]["키"]: "아니요"}})["결과"]["전체"] == 3


def test_취합하다_실패하면_파일과_규칙을_되돌린다(서버, 놓기, 첫취합, monkeypatch):
    폴더 = 서버.바탕 / "비품"
    전 = 폴더상태(폴더)
    d = 놓기(비품_가팀=([[*셋[0][:5], "빨강"]], [*제목[:5], "색깔"]))
    d["답"] = {서버.진행(d)["질문"]["키"]: "새칸"}
    monkeypatch.setattr(화면, "결과정리", lambda *a: 1 / 0)
    with pytest.raises(ZeroDivisionError):
        서버.진행(d)
    assert 폴더상태(폴더) == 전
    monkeypatch.undo()
    assert 서버.진행(d)["화면"] == "받기"   # 놓은 파일과 답이 남아 있어 다시 누르면 된다


def test_읽을_수_있는_엑셀이_없으면_이유를_알린다(서버):
    d = 서버.올리기("", "옛날.xls", b"x")
    서버.올리기(d["대기"], "깨짐.xlsx", b"x")
    with pytest.raises(m.안내오류, match="옛날.xls: .xlsx 파일이 아닙니다"):
        서버.진행(d)


def test_보낸_곳은_읽은_파일끼리_이름의_다른_부분만_보여_준다(서버, 놓기):
    나쁜행 = [["가", "두 개", 1, 2, "2026-01-02", None]]
    d = 놓기(비품_총무팀_202612=(나쁜행, 제목), 비품_영업팀_202612=(셋, 제목), 딴양식=([["x", "y"]], ["하나", "둘"]))
    r = 서버.진행({**d, "설정": 설정(서버.진행(d)["제안"])})["결과"]
    assert r["못읽음"] == 1 and {줄["곳"] for 줄 in r["행들"]} == {"총무팀", "영업팀"}


# ── 검사 방법 바꾸기 ──

def test_검사_방법을_바꾸면_바꾸지_않은_칸은_그대로_두고_다시_취합한다(서버, 첫취합):
    경로 = 서버.바탕 / "비품" / "규칙.xlsx"
    wb = load_workbook(경로)
    wb["열"]["B2"], wb["열"]["F2"] = "성명", "담당자 메모"
    wb["제출처"].append(["가팀", "김담당", "kim@example.test", "2026-12-31"])
    wb.save(경로)
    제안 = 서버.규칙보기({"작업": "비품"})["제안"]
    assert 제안["제출처"] == [["가팀", "김담당"]] and 제안["계산"][0]["켬"]
    for c in 제안["열"]:
        if c["이름"] == "비고":
            c["필수"] = True
    r = 서버.규칙저장({"작업": "비품", "설정": 설정(제안, 겹침=["이름", "날짜"], 제출처=[["가팀", "박담당"], ["나팀", ""]])})["결과"]
    assert r["고칠"] == 2 and "나팀" in r["알림"][0] and r["글"][0]["담당"] == "박담당"
    wb = load_workbook(경로)
    assert (wb["열"]["B2"].value, wb["열"]["F2"].value) == ("성명", "담당자 메모")
    assert [c.value for c in wb["제출처"][2]] == ["가팀", "박담당", "kim@example.test", "2026-12-31"]
    규 = m.규칙읽기(경로)
    assert 규.중복 == [["이름", "날짜"]] and 규.비교열 == ["이름", "날짜"]


def test_맞지_않는_검사_방법은_저장하지_않는다(서버, 첫취합):
    경로 = 서버.바탕 / "비품" / "규칙.xlsx"
    전 = 경로.read_bytes()
    제안 = 서버.규칙보기({"작업": "비품"})["제안"]
    with pytest.raises(m.안내오류):
        서버.규칙저장({"작업": "비품", "설정": 설정(제안, 계산=[["이름", "×", "단가", "금액"]])})
    assert 경로.read_bytes() == 전


# ── 화면과 명령의 결과 ──

@pytest.mark.parametrize("소재", ["비품", "재고", "지원금", "지원금_여러시트"])
def test_화면으로_합친_결과는_명령과_같다(tmp_path, 소재):
    서버 = 화면.화면서버(tmp_path / "내작업")
    예시 = 뿌리 / "예시" / 소재
    (서버.바탕 / 소재).mkdir(parents=True)
    shutil.copy(예시 / "규칙.xlsx", 서버.바탕 / 소재)
    번호 = None
    for p in m.받은파일목록(예시 / "받은파일"):
        번호 = 서버.올리기(번호, p.name, p.read_bytes())["대기"]
    d = {"대기": 번호, "답": {}}
    while (답 := 서버.진행(d))["화면"] == "묻기":
        d["답"][답["질문"]["키"]] = "함께" if 답["질문"]["종류"] == "시트" else "모름"
    명령 = tmp_path / "명령"
    shutil.copytree(예시, 명령, ignore=shutil.ignore_patterns("결과"))
    표들 = [load_workbook(p / "취합결과.xlsx") for p in (서버.바탕 / 소재 / "결과" / 답["결과"]["회차"], m.취합(명령)[0])]
    for 시트 in ("취합", "확인 필요", "제출 현황"):
        assert [list(wb[시트].values) for wb in 표들][0] == [list(wb[시트].values) for wb in 표들][1]


# ── 서버 ──

@pytest.fixture
def 접속(서버):
    열린것 = ThreadingHTTPServer(("127.0.0.1", 0), None)
    포트 = 열린것.server_address[1]
    열린것.RequestHandlerClass = 화면.처리기(서버, 포트)
    threading.Thread(target=열린것.serve_forever, daemon=True).start()

    def 보내기(방법, 주소, 내용=b"", 표=서버.표, 호스트=f"127.0.0.1:{포트}", **머리):
        c = http.client.HTTPConnection("127.0.0.1", 포트, timeout=5)
        c.request(방법, 주소, 내용 or None, {"Host": 호스트, "X-Token": 표, **머리})
        답 = c.getresponse()
        return 답.status, 답.read().decode()
    yield 보내기
    열린것.shutdown()
    열린것.server_close()


def test_확인값이_없거나_다른_주소로_온_요청은_받지_않는다(접속, 서버):
    assert 접속("GET", "/")[0] == 200 and 서버.표 in 접속("GET", "/")[1]
    assert 접속("GET", "/", 호스트="evil.test")[0] == 403
    assert 접속("POST", "/api/home", b"{}", 표="")[0] == 403
    assert 접속("POST", "/api/home", b"{}", 호스트="evil.test")[0] == 403
    assert json.loads(접속("POST", "/api/home", b"{}")[1]) == {"지난": []}
    assert 접속("POST", "/api/none", b"{}")[0] == 404 and 접속("GET", "/../README.md")[0] == 404


def test_폴더_경로와_큰_파일을_막는다(접속, 서버, tmp_path):
    번호 = json.loads(접속("POST", "/upload?stage=&name=..%2F..%2Fx.xlsx", b"x")[1])["대기"]
    assert [p.name for p in 서버.대기들[번호].파일들.iterdir()] == ["x.xlsx"] and not (tmp_path / "x.xlsx").exists()
    접속("POST", f"/upload?stage={번호}&name=..%5Cx.xlsx", b"y")
    assert sorted(p.name for p in 서버.대기들[번호].파일들.iterdir()) == ["x (2).xlsx", "x.xlsx"]
    assert 접속("POST", "/upload?name=a.xlsx", b"", **{"Content-Length": str(화면.최대크기 + 1)})[0] == 413
    assert 접속("POST", "/api/result", json.dumps({"작업": "../.."}).encode())[0] == 400


def test_뜻밖의_오류는_안내문으로_답한다(접속, 서버, monkeypatch, capsys):
    답 = 접속("POST", "/api/next", b"not json")
    assert 답[0] == 500 and "그대로 있습니다" in json.loads(답[1])["오류"]


def test_화면은_바깥_주소를_부르지_않는다():
    글 = (뿌리 / "화면.html").read_text(encoding="utf-8")
    assert set(re.findall(r"https?://[^'\"\s]+", 글)) == {"http://www.w3.org/2000/svg"} and "innerHTML" not in 글


def test_이미_켜져_있으면_그_화면을_연다(서버, monkeypatch, capsys):
    monkeypatch.setattr(화면, "이미켜짐", lambda 포트, 바탕: 포트 == 8796)
    연것 = []
    assert 화면.켜기(서버.바탕, 연것.append) == 0 and 연것 == ["http://127.0.0.1:8796/"]
