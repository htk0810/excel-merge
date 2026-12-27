import datetime as dt
import hashlib
import shutil
import subprocess
import sys
import unicodedata
from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import 취합 as m

제목 = ["이름", "수량", "단가", "금액", "날짜", "비고"]
좋은행 = ["홍가상", 2, 1000, 2000, dt.date(2026, 1, 2), None]


def 규칙쓰기(폴더, 열=None, 계산=(("수량", "×", "단가", "금액"),), 중복=(("이름, 날짜",),), 제출처=(("가팀", "김담당"), ("나팀", ""))):
    wb = Workbook()
    wb.active.title = "열"
    열 = 열 or [("이름", "성명", "글자", "예"), ("수량", "개수", "숫자", "예"), ("단가", "", "숫자", "예"),
              ("금액", "", "숫자", "예"), ("날짜", "", "날짜", "예"), ("비고", "", "글자", "")]
    for 이름, 머리, 줄들 in (("열", 4, 열), ("계산", 4, 계산), ("중복", 1, 중복), ("제출처", 2, 제출처)):
        ws = wb[이름] if 이름 in wb.sheetnames else wb.create_sheet(이름)
        ws.append(["제목"] * 머리)
        for 줄 in 줄들:
            ws.append(list(줄))
    폴더.mkdir(exist_ok=True)
    (폴더 / "받은파일").mkdir(exist_ok=True)
    wb.save(폴더 / "규칙.xlsx")


def 파일쓰기(폴더, 이름, 행들, 제목줄=제목, 앞=(), 손질=None):
    wb = Workbook()
    ws = wb.active
    for 줄 in [*앞, 제목줄, *행들]:
        ws.append(list(줄))
    if 손질:
        손질(wb)
    wb.save(폴더 / "받은파일" / 이름)


def 돌리기(폴더):
    결과 = m.실행(폴더)
    wb = load_workbook(결과 / "취합결과.xlsx")
    표 = {ws.title: [dict(zip([c.value for c in ws[1]], r)) for r in ws.iter_rows(min_row=2, values_only=True)] for ws in wb}
    return 결과, 표["취합"], 표["확인 필요"], {x["파일"] or x["제출처"]: x for x in 표["제출 현황"]}


@pytest.fixture
def 폴더(tmp_path):
    규칙쓰기(tmp_path / "일")
    return tmp_path / "일"


def test_정상파일은_모두_통과하고_출처가_남는다(폴더):
    파일쓰기(폴더, "가팀.xlsx", [좋은행], 앞=[["문서 제목"], []])
    파일쓰기(폴더, "나팀.xlsx", [["임가상", "1,000", 1, 1000, "2026. 1. 2.", "x"]], 제목줄=["성 명", "개수", *제목[2:]])
    _, 통과, 확인, 현황 = 돌리기(폴더)
    assert not 확인
    assert [(r["이름"], r["원래 파일"], r["행 번호"]) for r in 통과] == [("홍가상", "가팀.xlsx", 4), ("임가상", "나팀.xlsx", 2)]
    assert 통과[1]["수량"] == 1000 and 통과[1]["날짜"] == dt.datetime(2026, 1, 2)
    assert 현황["가팀.xlsx"]["상태"] == "완료" and 현황["가팀.xlsx"]["담당자"] == "김담당"


@pytest.mark.parametrize("칸,값,종류", [
    (0, "  ", "빈칸"), (4, None, "빈칸"),
    (1, "3명", "숫자"), (1, "약 100", "숫자"), (1, "1,00", "숫자"), (1, dt.date(2026, 1, 1), "숫자"), (1, True, "숫자"),
    (4, "26.1.2", "날짜"), (4, "01/02/2026", "날짜"), (4, "2026-02-30", "날짜"), (4, 46024, "날짜"), (4, "2026-1.2", "날짜"),
    (3, 2001, "계산"), (3, "=1+1", "수식"),
])
def test_문제가_있는_행은_확인으로_간다(폴더, 칸, 값, 종류):
    나쁜행 = list(좋은행)
    나쁜행[칸] = 값
    파일쓰기(폴더, "가팀.xlsx", [나쁜행, ["임가상", *좋은행[1:]]])
    결과, 통과, 확인, _ = 돌리기(폴더)
    assert len(통과) == 1 and [r["문제 종류"] for r in 확인] == [종류]
    assert "- 2행: " in (결과 / "요청문" / "가팀.txt").read_text(encoding="utf-8")


@pytest.mark.parametrize("값", ["2026-1-2", "2026.1.2", "2026/1/2", "2026년 1월 2일", "20260102", 20260102])
def test_뜻이_하나인_날짜는_같은_날짜가_된다(값):
    assert m.값바꾸기(값, "날짜") == dt.date(2026, 1, 2)


def test_문제가_여러개면_이유를_모두_적는다(폴더):
    파일쓰기(폴더, "가팀.xlsx", [[None, "셋", 1, 1, "언젠가", None]])
    assert 돌리기(폴더)[2][0]["문제 종류"] == "빈칸, 숫자, 날짜"


def test_중복은_다른_파일까지_비교하고_모두_보낸다(폴더):
    파일쓰기(폴더, "가팀.xlsx", [좋은행])
    파일쓰기(폴더, "나팀.xlsx", [["홍 가상", 1, 1, 1, "2026.1.2", None], [None, 1, 1, 1, "2026.1.2", None]])
    _, _, 확인, _ = 돌리기(폴더)
    assert [r["문제 종류"] for r in 확인] == ["중복", "중복", "빈칸"]
    assert "나팀.xlsx 2행" in 확인[0]["이유"]


def test_중복은_영문_대소문자를_가리지_않는다(폴더):
    파일쓰기(폴더, "가팀.xlsx", [["AK-1", *좋은행[1:]], ["ak-1", *좋은행[1:]]])
    assert [r["이름"] for r in 돌리기(폴더)[2]] == ["AK-1", "ak-1"]


@pytest.mark.parametrize("말", ["합 계", "총합계", "합계:", "소계 ："])
def test_합계행과_빈행은_빼고_번호를_남긴다(폴더, 말):
    파일쓰기(폴더, "가팀.xlsx", [좋은행, [], [말, None, None, 2000, None, None]])
    _, 통과, 확인, 현황 = 돌리기(폴더)
    assert len(통과) == 1 and not 확인
    assert 현황["가팀.xlsx"]["뺀 행"] == 1 and "4행" in 현황["가팀.xlsx"]["이유"]


def test_필수가_다_있으면_합계라는_글자가_있어도_자료다(폴더):
    파일쓰기(폴더, "가팀.xlsx", [["합계", *좋은행[1:]]])
    assert len(돌리기(폴더)[1]) == 1


@pytest.mark.parametrize("제목줄,말", [
    ([*제목, "성함"], "규칙에 없는 열"), ([*제목, "성명"], "두 번"), (제목[1:], "필수 열이 없습니다"), ([*제목, None], "제목 없이"),
])
def test_열이_이상하면_그_파일의_모든_행을_확인으로_보낸다(폴더, 제목줄, 말):
    자료 = 좋은행[1:] if len(제목줄) == 5 else [*좋은행, "남길 값"]
    파일쓰기(폴더, "가팀.xlsx", [자료], 제목줄=제목줄)
    _, 통과, 확인, _ = 돌리기(폴더)
    assert not 통과 and 말 in 확인[0]["이유"]
    assert len(제목줄) == 5 or "남길 값" in 확인[0]["규칙에 없는 열"]


def test_필수가_아닌_열이_없으면_취합하고_알린다(폴더):
    파일쓰기(폴더, "가팀.xlsx", [좋은행[:5]], 제목줄=제목[:5])
    _, 통과, _, 현황 = 돌리기(폴더)
    assert len(통과) == 1 and "비고" in 현황["가팀.xlsx"]["이유"]


def test_읽지_못하는_파일은_건너뛰고_나머지는_계속한다(폴더, capsys):
    파일쓰기(폴더, "가팀.xlsx", [좋은행])
    받은 = 폴더 / "받은파일"
    (받은 / "나팀 깨짐.xlsx").write_text("x")
    (받은 / "옛날.xls").write_text("x")
    (받은 / "~$가팀.xlsx").write_text("x")
    파일쓰기(폴더, "딴소재.xlsx", [[1, 2]], 제목줄=["품번", "위치"])
    파일쓰기(폴더, "병합.xlsx", [좋은행, 좋은행], 손질=lambda wb: wb.active.merge_cells("A1:A2"))
    _, 통과, _, 현황 = 돌리기(폴더)
    assert len(통과) == 1 and len(현황) == 5
    assert [현황[f]["상태"] for f in ("나팀 깨짐.xlsx", "옛날.xls", "딴소재.xlsx", "병합.xlsx")] == ["읽지 못함"] * 4
    assert "A1:A2" in 현황["병합.xlsx"]["이유"]
    assert "중복 비교에서 빠졌습니다" in capsys.readouterr().out


def test_자료가_없는_파일도_확인하게_한다(폴더):
    파일쓰기(폴더, "가팀.xlsx", [])
    결과, _, _, 현황 = 돌리기(폴더)
    assert 현황["가팀.xlsx"]["상태"] == "확인 필요" and (결과 / "요청문" / "가팀.txt").exists()


def 시트들쓰기(폴더, 이름, 시트들, 숨김=()):
    """시트들: {시트 이름: 줄들}"""
    wb = Workbook()
    wb.remove(wb.active)
    for 시트, 줄들 in 시트들.items():
        ws = wb.create_sheet(시트)
        for 줄 in 줄들:
            ws.append(list(줄))
        if 시트 in 숨김:
            ws.sheet_state = "hidden"
    wb.save(폴더 / "받은파일" / 이름)


둘째행 = ["임가상", 1, 500, 500, dt.date(2026, 1, 3), None]


def test_시트마다_제목_줄과_열_순서가_달라도_합친다(폴더):
    시트들쓰기(폴더, "가팀.xlsx", {
        "1반": [제목, 좋은행],
        "2반": [["2반 명단"], ["만든 날"], ["날짜", "금액", "단가", "개수", "성 명"], [dt.date(2026, 1, 3), 500, 500, 1, "임가상"]],
    })
    _, 통과, 확인, 현황 = 돌리기(폴더)
    assert not 확인
    assert [(r["이름"], r["금액"], r["시트"], r["행 번호"]) for r in 통과] == [("홍가상", 2000, "1반", 2), ("임가상", 500, "2반", 4)]
    assert 현황["가팀.xlsx"]["상태"] == "완료" and 현황["가팀.xlsx"]["읽은 행"] == 2
    assert "합친 시트: 1반 1행, 2반 1행" in 현황["가팀.xlsx"]["이유"]


def test_안내_시트와_빈_시트와_숨긴_시트(폴더):
    시트들쓰기(폴더, "가팀.xlsx", {"작성 안내": [["이 양식은 이렇게 적습니다"]], "빈 시트": [], "1반": [제목, 좋은행],
                             "새 양식": [제목], "예전": [제목, 둘째행]}, 숨김=["예전"])
    _, 통과, 확인, 현황 = 돌리기(폴더)
    이유 = 현황["가팀.xlsx"]["이유"]
    assert len(통과) == 2 and not 확인 and 현황["가팀.xlsx"]["상태"] == "완료"
    assert "읽지 않은 시트: 작성 안내" in 이유 and "숨긴 시트도 읽었습니다: 예전" in 이유 and "자료가 없는 시트: 새 양식" in 이유
    assert "빈 시트" not in 이유


@pytest.mark.parametrize("병합", [False, True])
def test_합치지_못한_시트가_있으면_확인하게_하고_나머지는_합친다(폴더, 병합):
    시트들쓰기(폴더, "가팀.xlsx", {"1반": [제목, 좋은행], "2반": [제목 if 병합 else ["이름", "수량", "몰라", "몰라2"], 둘째행]})
    if 병합:
        경로 = 폴더 / "받은파일" / "가팀.xlsx"
        wb = load_workbook(경로)
        wb["2반"].merge_cells("A1:A2")
        wb.save(경로)
    결과, 통과, 확인, 현황 = 돌리기(폴더)
    assert [r["이름"] for r in 통과] == ["홍가상"] and not 확인
    assert 현황["가팀.xlsx"]["상태"] == "확인 필요" and "'2반' 시트를 합치지 못했습니다" in 현황["가팀.xlsx"]["이유"]
    assert "'2반' 시트를 합치지 못했습니다" in (결과 / "요청문" / "가팀.txt").read_text(encoding="utf-8")


def test_한_시트의_열_문제는_다른_시트로_번지지_않는다(폴더):
    시트들쓰기(폴더, "가팀.xlsx", {"1반": [제목, 좋은행], "2반": [[*제목, "모르는 열"], [*둘째행, "x"]]})
    _, 통과, 확인, 현황 = 돌리기(폴더)
    assert [r["시트"] for r in 통과] == ["1반"]
    assert [(r["시트"], r["문제 종류"]) for r in 확인] == [("2반", "시트")] and "모르는 열" in 확인[0]["이유"]
    assert "'2반' 시트: '모르는 열'" in 현황["가팀.xlsx"]["이유"]


def test_파일_전체의_문제는_모든_시트의_행을_보낸다(폴더):
    시트들쓰기(폴더, "모름.xlsx", {"1반": [제목, 좋은행], "2반": [제목, 둘째행]})
    _, 통과, 확인, _ = 돌리기(폴더)
    assert not 통과 and len(확인) == 2


def test_중복은_시트_사이에서도_찾고_시트_이름으로_알린다(폴더):
    시트들쓰기(폴더, "가팀.xlsx", {"1반": [제목, 좋은행], "2반": [제목, 둘째행], "전체": [제목, 좋은행, 둘째행]})
    파일쓰기(폴더, "나팀.xlsx", [좋은행])
    결과, 통과, 확인, _ = 돌리기(폴더)
    assert not 통과 and len(확인) == 5
    글 = (결과 / "요청문" / "가팀.txt").read_text(encoding="utf-8")
    assert "- '2반' 시트 2행: 이름, 날짜 값이 이 파일 '전체' 시트 3행과 같습니다." in 글
    assert "가팀.xlsx '1반' 시트 2행" in (결과 / "요청문" / "나팀.txt").read_text(encoding="utf-8")


def test_합칠_시트가_하나도_없으면_읽지_못함이다(폴더):
    시트들쓰기(폴더, "가팀.xlsx", {"안내": [["설명"]], "2반": [["이름", "수량"], ["홍", 1]]})
    파일쓰기(폴더, "나팀.xlsx", [좋은행])
    _, 통과, _, 현황 = 돌리기(폴더)
    assert len(통과) == 1 and 현황["가팀.xlsx"]["상태"] == "읽지 못함" and "2반" in 현황["가팀.xlsx"]["이유"]


def test_시트별_합계행은_시트_이름과_함께_남긴다(폴더):
    합계 = ["합계", None, None, 2000, None, None]
    시트들쓰기(폴더, "가팀.xlsx", {"1반": [제목, 좋은행, 합계], "2반": [제목, 둘째행, 합계]})
    _, 통과, _, 현황 = 돌리기(폴더)
    assert len(통과) == 2 and 현황["가팀.xlsx"]["뺀 행"] == 2 and "'2반' 시트 3행" in 현황["가팀.xlsx"]["이유"]


def test_제출처(폴더):
    규칙쓰기(폴더, 제출처=[("가", ""), ("가팀", ""), ("나팀", ""), ("다팀", "")], 중복=())
    for 이름 in (unicodedata.normalize("NFD", "가팀") + ".xlsx", "나팀 1.xlsx", "나팀 2.xlsx", "모름.xlsx", "가팀 나팀.xlsx"):
        파일쓰기(폴더, 이름, [좋은행])
    _, 통과, 확인, 현황 = 돌리기(폴더)
    assert [r["원래 파일"] for r in 통과] == ["가팀.xlsx"] and 현황["가팀.xlsx"]["제출처"] == "가팀"   # 더 긴 이름, 맥 한글
    assert len(확인) == 4 and "2개" in 현황["나팀 1.xlsx"]["이유"] and "여러 곳" in 현황["가팀 나팀.xlsx"]["이유"]
    assert 현황["다팀"]["상태"] == "미제출"


def test_열_시트만_있어도_취합한다(폴더):
    규칙쓰기(폴더, 계산=(), 중복=(), 제출처=())
    파일쓰기(폴더, "아무거나.xlsx", [[*좋은행[:3], 9, *좋은행[4:]], 좋은행])
    assert len(돌리기(폴더)[1]) == 2


def test_수식처럼_생긴_글자는_실행되지_않는다(폴더):
    def 손질(wb):
        wb.active["F2"] = "=HYPERLINK(1)"
        wb.active["F2"].data_type = "s"
    파일쓰기(폴더, "가팀.xlsx", [좋은행], 손질=손질)
    결과 = 돌리기(폴더)[0]
    칸 = load_workbook(결과 / "취합결과.xlsx")["취합"]["F2"]
    assert 칸.value == "=HYPERLINK(1)" and 칸.data_type == "s"


def test_받은_파일은_바뀌지_않고_결과는_새_폴더에_쌓인다(폴더):
    파일쓰기(폴더, "가팀.xlsx", [좋은행])
    f = 폴더 / "받은파일" / "가팀.xlsx"
    전 = hashlib.sha256(f.read_bytes()).hexdigest()
    assert 돌리기(폴더)[0] != 돌리기(폴더)[0]
    assert hashlib.sha256(f.read_bytes()).hexdigest() == 전


def test_행수가_안맞으면_저장하지_않는다(폴더, monkeypatch):
    파일쓰기(폴더, "가팀.xlsx", [좋은행])
    원래 = m.파일읽기

    def 하나빠뜨림(*a):
        f = 원래(*a)
        f.행들.pop()
        return f
    monkeypatch.setattr(m, "파일읽기", 하나빠뜨림)
    with pytest.raises(m.안내오류, match="저장하지 않았습니다"):
        m.실행(폴더)
    assert not (폴더 / "결과").exists()


@pytest.mark.parametrize("바꿀것,말", [
    ({"열": [("이름", "", "문자", "")]}, "C2"), ({"열": [("이름", "", "글자", "O")]}, "D2"),
    ({"열": [("이름", "성명", "글자", ""), ("담당", "성명", "글자", "")]}, "두 번"),
    ({"계산": [("수량", "-", "없는열", "금액")]}, "C2"), ({"중복": [("없는열",)]}, "없는열"), ({"제출처": [("가", ""), ("가", "")]}, "A3"),
    ({"제출처": [("가", "", "주소아님", "")]}, "C2"), ({"제출처": [("가", "", "", "다음 주")]}, "D2"),
])
def test_규칙이_잘못되면_시작하지_않고_칸을_알려준다(폴더, 바꿀것, 말):
    규칙쓰기(폴더, **바꿀것)
    파일쓰기(폴더, "가팀.xlsx", [좋은행])
    with pytest.raises(m.안내오류, match=말):
        m.실행(폴더)


def test_초안을_고쳐_바로_취합하고_덮어쓰지_않는다(tmp_path, capsys):
    규칙쓰기(tmp_path / "x")
    파일쓰기(tmp_path / "x", "양식.xlsx", [], 앞=[["문서 제목"]])
    양식, 새 = tmp_path / "x" / "받은파일" / "양식.xlsx", tmp_path / "새"
    assert m.main(["초안", str(양식), str(새)]) == 0
    assert "2번째 줄" in capsys.readouterr().out
    wb = load_workbook(새 / "규칙.xlsx")
    assert [c.value for c in wb["열"]["A"]][1:] == 제목
    wb["열"]["C3"] = "숫자"
    wb.save(새 / "규칙.xlsx")
    파일쓰기(새, "a.xlsx", [좋은행])
    assert len(돌리기(새)[1]) == 1
    전 = (새 / "규칙.xlsx").read_bytes()
    assert m.main(["초안", str(양식), str(새)]) == 1
    assert (새 / "규칙.xlsx").read_bytes() == 전


def test_초안은_제목이_가장_많은_시트로_만들고_다른_이름은_따로_적는다(폴더, tmp_path, capsys):
    시트들쓰기(폴더, "양식.xlsx", {"작성 안내": [["이렇게 적습니다"]], "코드": [["코드", "뜻"], ["A", "가"]], "빈 시트": [],
                             "1반": [["1반 명단"], 제목], "2반": [["성명", "수 량", "뜻"], ["홍", 1, "x"]]})
    assert m.main(["초안", str(폴더 / "받은파일" / "양식.xlsx"), str(tmp_path / "새")]) == 0
    assert "'1반' 시트의 2번째 줄" in capsys.readouterr().out
    wb = load_workbook(tmp_path / "새" / "규칙.xlsx")
    assert [c.value for c in wb["열"]["A"]][1:] == 제목 and not any(c.value for c in wb["열"]["B"][1:])
    assert list(wb["다른 이름"].iter_rows(min_row=2, values_only=True)) == [("코드", "코드"), ("뜻", "코드, 2반"), ("성명", "2반")]
    파일쓰기(tmp_path / "새", "a.xlsx", [좋은행])
    assert len(돌리기(tmp_path / "새")[1]) == 1   # '다른 이름' 시트가 있어도 취합된다


def test_제목_줄이_없는_양식은_본_시트를_알리고_폴더를_남기지_않는다(폴더, tmp_path, capsys):
    시트들쓰기(폴더, "양식.xlsx", {"안내": [["설명"]], "빈 시트": []})
    assert m.main(["초안", str(폴더 / "받은파일" / "양식.xlsx"), str(tmp_path / "새")]) == 1
    assert "안내, 빈 시트" in capsys.readouterr().out and not (tmp_path / "새").exists()


@pytest.fixture
def 창(monkeypatch):
    """답을 차례로 넣고, 열린 파일과 폴더를 기록한다."""
    연것 = []
    monkeypatch.setattr(m, "열기", lambda p: 연것.append(p.name))

    def 넣기(*답들):
        답 = iter(답들)
        monkeypatch.setattr("builtins.input", lambda _="": next(답))
        return 연것
    return 넣기


def test_새_소재는_잘못_넣으면_다시_묻고_내작업에_만든다(폴더, tmp_path, 창, capsys):
    파일쓰기(폴더, "비품 신청 (1).xlsx", [좋은행])
    경로 = 폴더 / "받은파일" / "비품 신청 (1).xlsx"
    전 = 경로.read_bytes()
    (tmp_path / "메모.txt").write_text("x")
    (폴더 / "받은파일" / "깨짐.xlsx").write_text("x")
    바탕 = tmp_path / "내작업"
    (바탕 / "있음").mkdir(parents=True)
    연것 = 창("/없는/파일.xlsx", str(tmp_path / "메모.txt"), str(폴더 / "받은파일" / "깨짐.xlsx"),
            str(경로).replace(" ", "\\ ").replace("(", "\\(").replace(")", "\\)") + " ",
            "가/나", ".숨김", "있 음", "비품신청")
    m.새소재(바탕)
    글 = capsys.readouterr().out
    assert all(말 in 글 for 말 in ("찾지 못했습니다", ".xlsx 파일이 아닙니다", "열 수 없습니다", "쓸 수 없고", "이미 있습니다", "다음에 할 일"))
    assert sorted(p.name for p in 바탕.iterdir()) == sorted(["있음", "비품신청"])
    assert 연것 == ["받은파일", "규칙.xlsx"] and not list((바탕 / "비품신청" / "받은파일").iterdir()) and 경로.read_bytes() == 전


@pytest.mark.parametrize("이름까지", [False, True])
def test_그냥_엔터를_누르면_만들지_않는다(폴더, tmp_path, 창, 이름까지):
    파일쓰기(폴더, "a.xlsx", [좋은행])
    창(*([str(폴더 / "받은파일" / "a.xlsx")] if 이름까지 else []), "")
    m.새소재(tmp_path / "내작업")
    assert not (tmp_path / "내작업").exists()


@pytest.mark.parametrize("꼴", ["{}", "'{}'", '"{}"', "  {}  "])
def test_끌어다_놓은_경로(tmp_path, 꼴):
    경로 = tmp_path / "가 나.xlsx"
    경로.write_text("x")
    assert m.끌어온경로(꼴.format(경로)) == 경로


def test_윈도우에서_끌어다_놓은_경로(tmp_path, monkeypatch):
    monkeypatch.setattr(m.sys, "platform", "win32")
    assert str(m.끌어온경로('"C:\\자료 1\\가.xlsx"')) == "C:\\자료 1\\가.xlsx"


def test_빈폴더와_없는규칙은_안내만_한다(폴더, tmp_path, capsys):
    assert m.main(["실행", str(폴더)]) == 1 and m.main(["실행", str(tmp_path)]) == 1
    assert "비어 있습니다" in capsys.readouterr().out


# ── 실제 공공기관 자료에서 막힌 것 ─────────────────────────

def test_세로로_병합된_글자와_날짜는_채우고_없는_행은_만들지_않는다(폴더):
    규칙쓰기(폴더, 중복=())
    def 손질(wb):
        wb.active.merge_cells("A2:A6")   # 자료는 4행까지
        wb.active.merge_cells("E2:E3")
    파일쓰기(폴더, "가팀.xlsx", [좋은행, [None, 3, 1000, 3000, None, None], [None, 4, 1000, 4000, dt.date(2026, 1, 5), None]], 손질=손질)
    _, 통과, 확인, 현황 = 돌리기(폴더)
    assert not 확인 and [(r["이름"], r["수량"], r["날짜"].day, r["행 번호"]) for r in 통과] == [("홍가상", 2, 2, 2), ("홍가상", 3, 2, 3), ("홍가상", 4, 5, 4)]
    assert "이름 A2:A6" in 현황["가팀.xlsx"]["이유"] and 현황["가팀.xlsx"]["상태"] == "완료"


def test_세로로_병합된_숫자는_채우지_않고_확인으로_보낸다(폴더):
    파일쓰기(폴더, "가팀.xlsx", [좋은행, ["임가상", 2, 1000, None, dt.date(2026, 1, 3), "없음"], ["정가상", *좋은행[1:]]],
         손질=lambda wb: wb.active.merge_cells("D2:D3"))
    결과, 통과, 확인, _ = 돌리기(폴더)
    assert [r["이름"] for r in 통과] == ["정가상"]
    assert [(r["문제 종류"], r["금액"]) for r in 확인] == [("병합", 2000), ("병합", None)] and "D2:D3" in 확인[1]["이유"]
    assert "3행: 금액이 D2:D3에 병합되어" in (결과 / "요청문" / "가팀.txt").read_text(encoding="utf-8")


@pytest.mark.parametrize("범위", ["C2:D2", "A2:B3"])
def test_여러_열에_걸친_병합은_확인으로_보낸다(폴더, 범위):
    파일쓰기(폴더, "가팀.xlsx", [좋은행, ["임가상", *좋은행[1:]], ["정가상", *좋은행[1:]]], 손질=lambda wb: wb.active.merge_cells(범위))
    _, 통과, 확인, _ = 돌리기(폴더)
    assert len(통과) + len(확인) == 3 and all("병합" in r["문제 종류"] and 범위 in r["이유"] for r in 확인)
    assert len(확인) == (1 if 범위 == "C2:D2" else 2)


def test_규칙에_없는_열의_병합과_합계_행의_병합은_문제가_아니다(폴더):
    def 손질(wb):
        wb.active.merge_cells("H2:J4")
        wb.active.merge_cells("A3:C3")
    파일쓰기(폴더, "가팀.xlsx", [좋은행, ["합계", None, None, 2000]], 손질=손질)
    _, 통과, 확인, 현황 = 돌리기(폴더)
    assert len(통과) == 1 and not 확인 and 현황["가팀.xlsx"]["뺀 행"] == 1


@pytest.mark.parametrize("적힌값,읽은값", [
    ("2026.11.03. 16:20", (3, 16, 20)), ("2026년 11월 04일(수) 16:48", (4, 16, 48)), ("2026년 11월 25일 (수) 14:24", (25, 14, 24)),
    ("2026-11-06, 14:20", (6, 14, 20)), ("2026. 11. 03.(화)\n16:19", (3, 16, 19)), ("2026-11-18\n15:20", (18, 15, 20)),
    ("2026.11.17(화) 07:05:30", (17, 7, 5)), ("2026/11/02 14:01", (2, 14, 1)), ("2026-11-2 14:31", (2, 14, 31)),
    ("20261103 9:05", (3, 9, 5)), ("2026.11.02.13:50", (2, 13, 50)), ("2026-11-02(월요일)", (2, 0, 0)), ("2026년 11월 2일8:00", (2, 8, 0)),
])
def test_요일과_시각이_붙은_날짜를_읽는다(적힌값, 읽은값):
    값 = m.값바꾸기(적힌값, "날짜")
    assert (값.day, getattr(값, "hour", 0), getattr(값, "minute", 0)) == 읽은값 and (값.year, 값.month) == (2026, 11)


@pytest.mark.parametrize("적힌값", [
    "2026-11-214:31", "2026-11-03 25:10", "2026-11-03 14:60", "2026-11-03 오후 2:30", "2026-11-03 14시 30분",
    "2026-11-03, 2026-11-04", "2026-11-03(화", "2026-11-31 10:00", "2026-11-2 1", "2026-11-03(화) 외",
])
def test_뜻이_둘이거나_없는_시각은_읽지_않는다(적힌값):
    with pytest.raises(ValueError):
        m.값바꾸기(적힌값, "날짜")


def test_요일이_틀리면_이유를_알린다(폴더):
    파일쓰기(폴더, "가팀.xlsx", [[*좋은행[:4], "2026-11-02(화) 10:00", None]])
    _, 통과, 확인, _ = 돌리기(폴더)
    assert not 통과 and "요일이 날짜와 맞지 않습니다(2026-11-02은 월요일)" in 확인[0]["이유"]


def test_시각까지_같아야_중복이다(폴더):
    파일쓰기(폴더, "가팀.xlsx", [[*좋은행[:4], t, None] for t in ("2026.1.2. 10:00", "2026-01-02(금) 10:00", "2026-01-02 11:00", "2026-01-02")])
    _, 통과, 확인, _ = 돌리기(폴더)
    assert [r["행 번호"] for r in 확인] == [2, 3] and [r["행 번호"] for r in 통과] == [4, 5]


def test_내역_없음_행은_따로_센다(폴더, capsys):
    파일쓰기(폴더, "가팀.xlsx", [좋은행, ["임가상", "집행내역 없음", None, None, None, None], ["정가상", None, None, "해 당 없 음", "-", None]],
         손질=lambda wb: wb.active.merge_cells("B3:F3"))
    파일쓰기(폴더, "나팀.xlsx", [["임가상", "해당사항 없음", None, None, None, None]])
    결과, 통과, 확인, 현황 = 돌리기(폴더)
    assert len(통과) == 1 and not 확인
    assert 현황["가팀.xlsx"]["뺀 행"] == 2 and "내역 없음 행을 뺐습니다: 3행, 4행" in 현황["가팀.xlsx"]["이유"]
    assert 현황["나팀.xlsx"]["상태"] == "완료" and not list((결과 / "요청문").iterdir())
    assert "내역 없음: 3" in capsys.readouterr().out


@pytest.mark.parametrize("줄", [
    ["홍가상", None, None, 2000, None, "없음"], ["홍가상", None, None, None, dt.date(2026, 1, 2), "없음"],
    ["홍가상", None, None, None, None, "특이사항 없음"], ["홍가상", None, None, "=1+1", None, "없음"],
])
def test_값이_있거나_다른_말이면_내역_없음으로_빼지_않는다(폴더, 줄):
    파일쓰기(폴더, "가팀.xlsx", [줄])
    _, 통과, 확인, 현황 = 돌리기(폴더)
    assert not 통과 and len(확인) == 1 and 현황["가팀.xlsx"]["뺀 행"] == 0


def 선택규칙쓰기(폴더, 시트, 제목, 줄들):
    경로 = 폴더 / "규칙.xlsx"
    wb = load_workbook(경로)
    ws = wb.create_sheet(시트)
    ws.append(제목)
    for 줄 in 줄들:
        ws.append(줄)
    wb.save(경로)
    wb.close()


def test_사전점검과_취합에_같은_시트_선택_규칙을_쓴다(폴더):
    선택규칙쓰기(폴더, "시트 선택", ["동작", "이름"], [
        ["포함", "자료*"], ["제외", "자료 예시"],
    ])
    시트들쓰기(폴더, "가팀.xlsx", {
        "자료 가": [제목, 좋은행], "자료 예시": [제목, 좋은행], "전체": [제목, 좋은행],
        "자료 다른 양식": [["납품번호", "물품"], ["A", "상자"]],
    })
    시트들쓰기(폴더, "나팀.xlsx", {"전체": [제목, 둘째행]})
    점검표 = load_workbook(m.점검(폴더))
    assert [(줄[1], 줄[3]) for 줄 in list(점검표["시트 점검"].values)[1:]] == [
        ("자료 가", "취합 가능"), ("자료 예시", "제외"), ("전체", "제외"),
        ("자료 다른 양식", "읽지 못함"), ("전체", "제외"),
    ]
    결과, 통과, 확인, 현황 = 돌리기(폴더)
    assert [r["시트"] for r in 통과] == ["자료 가"]
    assert not 확인
    assert 현황["가팀.xlsx"]["상태"] == "확인 필요"
    assert "자료 예시" in 현황["가팀.xlsx"]["이유"]
    assert 현황["나팀.xlsx"]["상태"] == "제외"
    assert not (결과 / "요청문" / "나팀.txt").exists()


def test_점검표에서_승인한_이름만_반영하고_충돌하면_저장하지_않는다(폴더):
    파일쓰기(폴더, "가팀.xlsx", [좋은행], 제목줄=["성함", *제목[1:]])
    (폴더 / "받은파일" / "예전.xls").touch()
    규칙경로 = 폴더 / "규칙.xlsx"
    원래 = 규칙경로.read_bytes()
    점검경로 = m.점검(폴더)
    wb = load_workbook(점검경로)
    assert list(wb["열 매핑"].values)[1][:3] == ("성함", "이름", None)
    assert list(wb["시트 점검"].values)[1][3] == "확인 필요"
    assert "필수 열이 없습니다: 이름" in list(wb["시트 점검"].values)[1][4]
    assert list(wb["시트 점검"].values)[2][3] == "읽지 못함"
    assert set((폴더 / "결과").iterdir()) == {점검경로}
    assert m.매핑반영(폴더) == 0 and 규칙경로.read_bytes() == 원래

    wb["열 매핑"]["C2"] = "이름"
    wb["열 매핑"].append(["성함", None, "수량", "가팀.xlsx", "Sheet"])
    wb.save(점검경로)
    with pytest.raises(m.안내오류, match="이미"):
        m.매핑반영(폴더)
    assert 규칙경로.read_bytes() == 원래

    wb["열 매핑"].delete_rows(3)
    wb.save(점검경로)
    assert m.매핑반영(폴더) == 1
    assert m.매핑반영(폴더) == 0
    assert len(돌리기(폴더)[1]) == 1


def 재제출표(폴더):
    결과 = m.실행(폴더)
    wb = load_workbook(결과 / "취합결과.xlsx")
    with비교 = list(wb["재제출 비교"].values)
    return [dict(zip(with비교[0], 줄)) for 줄 in with비교[1:]]


def test_재제출_비교는_행을_옮겨도_해결_남은_새_오류와_값_변경을_찾는다(폴더):
    선택규칙쓰기(폴더, "재제출 비교", ["열"], [["이름"], ["날짜"]])
    시트들쓰기(폴더, "가팀.xlsx", {"원래": [
        제목, ["수정할 사람", "2개", 1000, 2000, 좋은행[4], "이전"],
        ["남길 사람", 2, 1000, 2500, 좋은행[4]], ["삭제할 사람", *좋은행[1:]],
    ]})
    assert 재제출표(폴더)[0]["상태"] == "비교 기준 저장"
    m.점검(폴더)
    시트들쓰기(폴더, "가팀.xlsx", {"새 시트": [
        제목, ["남길 사람", 2, 1000, 2600, 좋은행[4]],
        ["수정할 사람", 2, 1500, 3000, 좋은행[4], "이번"],
        ["추가할 사람", *좋은행[1:]], ["남길 사람", *둘째행[1:]],
    ]})
    표 = 재제출표(폴더)
    상태 = {줄["상태"] for 줄 in 표}
    assert {"해결된 오류", "남은 오류", "값 변경", "추가 행", "삭제 행"} <= 상태
    해결 = next(줄 for 줄 in 표 if 줄["상태"] == "해결된 오류")
    assert (해결["이전 위치"], 해결["이번 위치"]) == ("원래 2행", "새 시트 3행")
    assert any(줄["항목"] == "단가" and 줄["이번 값·오류"] == 1500 for 줄 in 표)

    파일쓰기(폴더, "가팀.xlsx", [["수정할 사람", 2, None, 3000, 좋은행[4], "이번"]])
    assert any(줄["상태"] == "새 오류" and 줄["항목"] == "빈칸" for 줄 in 재제출표(폴더))


def test_재제출_비교는_식별_불가나_읽지_못한_시트를_삭제로_처리하지_않는다(폴더):
    선택규칙쓰기(폴더, "재제출 비교", ["열"], [["이름"]])
    시트들쓰기(폴더, "가팀.xlsx", {"자료": [제목, 좋은행, 둘째행], "별도": [제목, ["별도", *좋은행[1:]]]})
    재제출표(폴더)
    시트들쓰기(폴더, "가팀.xlsx", {"자료": [제목, 좋은행, 좋은행, [None, *둘째행[1:]]],
                             "별도": [["이름", "모르는 열"], ["별도", 5]]})
    표 = 재제출표(폴더)
    assert "삭제 행" not in {줄["상태"] for 줄 in 표}
    assert any("같은 식별값" in (줄["이유"] or "") for 줄 in 표)
    assert any("값이 비었거나" in (줄["이유"] or "") for 줄 in 표)
    assert any("일부 시트" in (줄["이유"] or "") for 줄 in 표)


def test_재제출_비교는_규칙이_달라지면_새_기준을_저장한다(폴더):
    선택규칙쓰기(폴더, "재제출 비교", ["열"], [["이름"]])
    파일쓰기(폴더, "가팀.xlsx", [좋은행])
    재제출표(폴더)
    경로 = 폴더 / "규칙.xlsx"
    wb = load_workbook(경로)
    wb["재제출 비교"].append(["날짜"])
    wb.save(경로)
    assert [줄["상태"] for 줄 in 재제출표(폴더)] == ["비교 기준 저장"]
    assert [줄["상태"] for 줄 in 재제출표(폴더)] == ["비교 기준", "변경 없음"]


def test_더블클릭_메뉴에서_점검표를_열고_승인한_이름을_반영한다(폴더, 창, monkeypatch):
    monkeypatch.setattr(m, "__file__", str(폴더.parent / "취합.py"))
    파일쓰기(폴더, "가팀.xlsx", [좋은행], 제목줄=["성함", *제목[1:]])
    연것 = 창("점검  1", "반영 1", "1")
    assert m.main([]) == 0
    경로 = 폴더 / "결과" / "점검결과.xlsx"
    wb = load_workbook(경로)
    wb["열 매핑"]["C2"] = "이름"
    wb.save(경로)
    wb.close()
    assert m.main([]) == 0
    assert m.main([]) == 0
    assert 연것[0] == 경로.name and len(연것) == 2
    결과 = load_workbook(폴더 / "결과" / 연것[1] / "취합결과.xlsx")
    assert 결과["취합"]["A2"].value == 좋은행[0]


def test_시트_이름은_띄어쓰기가_달라도_맞추고_맞는_시트가_없으면_알린다(폴더, capsys):
    선택규칙쓰기(폴더, "시트 선택", ["동작", "이름"], [["제외", "작성예시"], ["제외", "견본"]])
    시트들쓰기(폴더, "가팀.xlsx", {"자료": [제목, 좋은행], "작성 예시": [제목, 둘째행]})
    assert [r["시트"] for r in 돌리기(폴더)[1]] == ["자료"]
    m.실행(폴더)
    화면 = capsys.readouterr().out
    assert "3행의 '견본'에 맞는 시트가 받은 파일에 없습니다" in 화면 and "'작성예시'" not in 화면
    줄들 = list(load_workbook(m.점검(폴더))["시트 점검"].values)
    assert 줄들[-1][:4] == ("규칙.xlsx", "시트 선택", None, "확인 필요") and "견본" in 줄들[-1][4]
    assert "견본" in capsys.readouterr().out


def test_다시_점검해도_적어_둔_승인이_남고_못_옮긴_승인은_알린다(폴더, capsys):
    파일쓰기(폴더, "가팀.xlsx", [좋은행], 제목줄=["성함", *제목[1:]])
    파일쓰기(폴더, "나팀.xlsx", [둘째행], 제목줄=[제목[0], "수량(개)", *제목[2:]])
    경로 = m.점검(폴더)
    wb = load_workbook(경로)
    wb["열 매핑"]["C2"], wb["열 매핑"]["C3"] = "이름", "수량"
    wb.save(경로)
    m.점검(폴더)
    assert [줄[2] for 줄 in list(load_workbook(경로)["열 매핑"].values)[1:]] == ["이름", "수량"]
    assert "옮기지 않았습니다" not in capsys.readouterr().out
    (폴더 / "받은파일" / "나팀.xlsx").unlink()
    m.점검(폴더)
    assert [줄[2] for 줄 in list(load_workbook(경로)["열 매핑"].values)[1:]] == ["이름"]
    assert "승인 1개" in capsys.readouterr().out
    m.매핑반영(폴더)
    m.점검(폴더)   # 이미 반영한 승인은 빠져도 알리지 않는다
    assert "옮기지 않았습니다" not in capsys.readouterr().out


def test_전의_점검표를_열_수_없으면_덮어쓰지_않는다(폴더):
    파일쓰기(폴더, "가팀.xlsx", [좋은행])
    경로 = m.점검(폴더)
    경로.write_bytes(b"broken")
    with pytest.raises(m.안내오류, match="점검을 멈췄습니다"):
        m.점검(폴더)
    assert 경로.read_bytes() == b"broken"


def test_재제출에서_통째로_사라지거나_생긴_열을_한_줄로_알린다(폴더):
    선택규칙쓰기(폴더, "재제출 비교", ["열"], [["이름"]])
    있음 = [[*좋은행[:5], "메모"], [*둘째행[:5], None]]
    파일쓰기(폴더, "가팀.xlsx", 있음)
    재제출표(폴더)
    파일쓰기(폴더, "가팀.xlsx", [줄[:5] for 줄 in 있음], 제목줄=제목[:5])
    표 = 재제출표(폴더)
    assert [줄["상태"] for 줄 in 표] == ["비교 기준", "열 사라짐"]
    assert (표[1]["항목"], 표[1]["이전 값·오류"]) == ("비고", "값이 적힌 행 1개")
    파일쓰기(폴더, "가팀.xlsx", 있음)
    표 = 재제출표(폴더)
    assert [줄["상태"] for 줄 in 표] == ["비교 기준", "열 추가"] and 표[1]["이번 값·오류"] == "값이 적힌 행 1개"


def test_같은_뜻의_이름을_더하기만_하면_이어서_비교한다(폴더):
    선택규칙쓰기(폴더, "재제출 비교", ["열"], [["이름"]])
    파일쓰기(폴더, "가팀.xlsx", [좋은행], 제목줄=[제목[0], "수량(개)", *제목[2:]])
    재제출표(폴더)
    경로 = m.점검(폴더)
    wb = load_workbook(경로)
    wb["열 매핑"]["C2"] = "수량"
    wb.save(경로)
    m.매핑반영(폴더)
    표 = 재제출표(폴더)
    assert 표[0]["상태"] == "비교 기준" and "더한 이름: 수량(개) → 수량" in 표[0]["이유"]
    assert "해결된 오류" in {줄["상태"] for 줄 in 표}
    wb = load_workbook(폴더 / "규칙.xlsx")
    next(줄[1] for 줄 in wb["열"].iter_rows(min_row=2) if 줄[0].value == "수량").value = None   # 이름을 빼면 새 기준
    wb.save(폴더 / "규칙.xlsx")
    assert [줄["상태"] for 줄 in 재제출표(폴더)] == ["비교 기준 저장"]


def test_채점은_점검표를_회차로_보지_않는다(tmp_path):
    뿌리 = Path(m.__file__).parent
    방 = shutil.copytree(뿌리 / "예시" / "비품", tmp_path / "비품", ignore=shutil.ignore_patterns("결과"))
    m.실행(방)
    m.점검(방)
    답 = subprocess.run([sys.executable, 뿌리 / "시험자료" / "채점.py", 방], capture_output=True, text=True)
    assert 답.returncode == 0, 답.stderr
