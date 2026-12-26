import datetime as dt
import hashlib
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
    파일쓰기(폴더, "병합.xlsx", [좋은행, 좋은행], 손질=lambda wb: wb.active.merge_cells("A2:A3"))
    _, 통과, _, 현황 = 돌리기(폴더)
    assert len(통과) == 1 and len(현황) == 5
    assert [현황[f]["상태"] for f in ("나팀 깨짐.xlsx", "옛날.xls", "딴소재.xlsx", "병합.xlsx")] == ["읽지 못함"] * 4
    assert "A2:A3" in 현황["병합.xlsx"]["이유"]
    assert "중복 비교에서 빠졌습니다" in capsys.readouterr().out


def test_자료가_없는_파일도_확인하게_한다(폴더):
    파일쓰기(폴더, "가팀.xlsx", [])
    결과, _, _, 현황 = 돌리기(폴더)
    assert 현황["가팀.xlsx"]["상태"] == "확인 필요" and (결과 / "요청문" / "가팀.txt").exists()


def test_둘째_시트는_읽지_않고_알린다(폴더):
    파일쓰기(폴더, "가팀.xlsx", [좋은행], 손질=lambda wb: wb.create_sheet("추가분").append(["홍"]))
    assert "추가분" in 돌리기(폴더)[3]["가팀.xlsx"]["이유"]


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


def test_빈폴더와_없는규칙은_안내만_한다(폴더, tmp_path, capsys):
    assert m.main(["실행", str(폴더)]) == 1 and m.main(["실행", str(tmp_path)]) == 1
    assert "비어 있습니다" in capsys.readouterr().out
