"""화면의 짝짓기와 중복 기준 제안을 재려고 만든 가상 자료 두 가지. 제안하는 코드를 고정한 뒤에 만들었다.

    python 시험자료/처음보는소재.py 새폴더

교육신청은 사번과 과정 코드, 차량운행은 차량번호와 운행일과 출발 시각이 모두 같으면 중복이다.
규칙.xlsx는 채점에만 쓰는 정답이다.
"""
import datetime as dt
import random
import sys
from pathlib import Path

from openpyxl import Workbook

성 = list("김이박최정강조윤장임")
글 = list("가나다라마바사아자하")


def 날짜(r, d):
    return r.choice([f"{d:%Y-%m-%d}", f"{d:%Y.%m.%d}", f"{d.year}년 {d.month}월 {d.day}일", dt.datetime.combine(d, dt.time())])


def 돈(r, v):
    return r.choice([v, f"{v:,}", str(v)])


def 교육(r):
    과정들 = [("EXC-01", "엑셀 기초", 12000), ("EXC-02", "엑셀 함수", 15000), ("SAF-01", "산업 안전", 8000), ("COM-03", "의사소통", 11000), ("LAW-02", "개인정보 보호", 9000)]
    팀들 = ["생산팀", "품질팀", "구매팀", "연구팀", "총무팀", "영업팀", "물류팀", "전산팀"]
    for i, 팀 in enumerate(팀들):
        줄들, 본것 = [], set()
        사람들 = [(f"{2015 + r.randrange(11)}{i}{n:02d}", r.choice(성) + r.choice(글) + r.choice(글)) for n in range(14)]
        while len(줄들) < 24:
            (사번, 이름), (코드, 과정, 단가) = r.choice(사람들), r.choice(과정들)
            if (사번, 코드) in 본것:
                continue
            본것.add((사번, 코드))
            시간 = r.choice([2, 4, 6, 8])
            줄들.append([팀, 사번, 이름, 코드, 과정, 날짜(r, dt.date(2027, 2, 1) + dt.timedelta(r.randrange(26))), 시간, 돈(r, 단가), 돈(r, 시간 * 단가), None if r.random() < .8 else "오후 희망"])
        if i % 2:   # 같은 신청을 날짜만 다르게 두 번 냄
            줄 = list(줄들[3])
            줄[5] = 날짜(r, dt.date(2027, 2, 27))
            줄들.append(줄)
        if i % 3 == 0:
            줄들.append(list(줄들[8]))
        yield f"{팀}_교육신청", 줄들


def 차량(r):
    곳들 = ["본사", "평택공장", "인천항", "대전지점", "물류센터", "시청", "협력사"]
    for i, 부서 in enumerate(["영업1과", "영업2과", "시설과", "배송과", "구매과", "관리과", "기술과"]):
        줄들, 본것 = [], set()
        차들 = [f"{r.randrange(10, 99)}{r.choice('가나다라마')} {r.randrange(1000, 9999)}" for _ in range(3)]
        while len(줄들) < 30:
            차, 날, 시각 = r.choice(차들), dt.date(2027, 1, 4) + dt.timedelta(r.randrange(25)), f"{r.randrange(8, 18):02d}:{r.choice(['00', '30'])}"
            if (차, 날, 시각) in 본것:
                continue
            본것.add((차, 날, 시각))
            전 = r.randrange(20000, 90000)
            거리 = r.randrange(8, 240)
            줄들.append([차, r.choice(성) + r.choice(글) + r.choice(글), 날짜(r, 날), 시각, r.choice(곳들), r.choice(["납품", "회의", "현장 점검", "자재 수령"]), 돈(r, 전), 거리, 돈(r, 전 + 거리)])
        if i % 2 == 0:
            줄들 += [list(줄들[5]), [*줄들[11][:5], "기타", *줄들[11][6:]]]
        yield f"차량운행일지_{부서}", 줄들


소재들 = {
    "교육신청": (교육, "글자 글자 글자 글자 글자 날짜 숫자 숫자 숫자 글자".split(), [
        ["부서", "소속팀", "근무 부서"], ["사번", "직원번호", "사원 번호"], ["성명", "신청인", "이름"], ["과정코드", "과정 번호", "강좌코드"], ["과정명", "교육명", "강좌"],
        ["교육일", "수강일", "희망 날짜"], ["교육시간", "시수", "이수 시간"], ["시간당 단가", "시간당 금액", "단가"], ["교육비", "총 교육비", "합계"], ["비고", "요청사항", "특이사항"]],
        "사번, 과정코드", ("교육시간", "×", "시간당 단가", "교육비")),
    "차량운행": (차량, "글자 글자 날짜 글자 글자 글자 숫자 숫자 숫자".split(), [
        ["차량번호", "차 번호", "번호판"], ["운전자", "운행자", "사용자"], ["운행일", "사용일", "날짜"], ["출발시각", "출발 시간", "나간 시각"], ["도착지", "목적지", "행선지"],
        ["운행목적", "용무", "사유"], ["출발 계기판", "출발 전 거리", "시작 km"], ["운행거리", "주행거리", "이동 km"], ["도착 계기판", "도착 후 거리", "끝 km"]],
        "차량번호, 운행일, 출발시각", ("출발 계기판", "+", "운행거리", "도착 계기판")),
}


def 만들기(바탕: Path):
    for 번호, (소재, (줄만들기, 종류들, 이름들, 중복, 계산)) in enumerate(소재들.items()):
        r, 폴더 = random.Random(270 + 번호), 바탕 / 소재
        (폴더 / "받은파일").mkdir(parents=True)
        for 파일, 줄들 in 줄만들기(r):
            wb = Workbook()
            ws = wb.active
            if r.random() < .5:
                ws.append([파일.replace("_", " ")])
            ws.append([r.choices(이름, [6, 2, 2])[0] for 이름 in 이름들])
            for 줄 in 줄들:
                ws.append(줄)
            wb.save(폴더 / "받은파일" / f"{파일}.xlsx")
        규 = Workbook()
        ws = 규.active
        ws.title = "열"
        ws.append(["열 이름", "같은 뜻의 이름", "종류", "필수"])
        for 이름, 종류 in zip(이름들, 종류들):
            ws.append([이름[0], ", ".join(이름[1:]), 종류, None if 이름[0] == "비고" else "예"])
        for 시트, 제목, 줄 in [("계산", ["왼쪽 열", "기호", "오른쪽", "결과 열"], 계산), ("중복", ["함께 비교할 열"], [중복])]:
            ws = 규.create_sheet(시트)
            ws.append(제목)
            ws.append(줄)
        규.save(폴더 / "규칙.xlsx")


if __name__ == "__main__":
    만들기(Path(sys.argv[1]))
