"""가상 엑셀 파일과 정답표를 만드는 공통 도구. 이름, 마을, 금액은 모두 지어낸 값이다."""
import csv
import datetime as dt
import random
from pathlib import Path

from openpyxl import Workbook

루트 = Path(__file__).resolve().parent.parent
예시 = 루트 / "예시"
성 = "김이박최정강조윤장임한오서신권황안송류홍"
이름1 = "가나다라마바사아자차하민서지현우진도연수은"
이름2 = "준호영희숙철민아름빛솔결찬혁윤별람온결슬기"


def 사람이름(r: random.Random) -> str:
    return r.choice(성) + r.choice(이름1) + r.choice(이름2)


def 날짜(r, 시작, 끝) -> dt.date:
    return 시작 + dt.timedelta(days=r.randrange((끝 - 시작).days + 1))


def 날짜표기(r, d):
    """같은 날짜를 사람마다 다르게 적는 모습. 모두 뜻이 하나인 표기다."""
    return r.choice([
        d, d, d, f"{d:%Y-%m-%d}", f"{d.year}.{d.month}.{d.day}", f"{d.year}. {d.month}. {d.day}.",
        f"{d.year}/{d.month}/{d.day}", f"{d.year}년 {d.month}월 {d.day}일", f"{d:%Y%m%d}",
    ])


def 숫자표기(r, n):
    return r.choice([n, n, n, f"{n:,}", str(n)])


def 규칙저장(폴더: Path, 열, 계산=(), 중복=(), 제출처=()):
    wb = Workbook()
    wb.remove(wb.active)
    for 이름, 제목, 줄들 in (
        ("열", ["열 이름", "같은 뜻의 이름", "종류", "필수"], 열),
        ("계산", ["왼쪽 열", "기호", "오른쪽", "결과 열"], 계산),
        ("중복", ["함께 비교할 열"], 중복),
        ("제출처", ["제출처", "담당자", "이메일", "마감일"], 제출처),
    ):
        ws = wb.create_sheet(이름)
        ws.append(제목)
        for 줄 in 줄들:
            ws.append(list(줄))
        for i in range(1, len(제목) + 1):
            ws.column_dimensions["ABCD"[i - 1]].width = 24
    폴더.mkdir(parents=True, exist_ok=True)
    wb.save(폴더 / "규칙.xlsx")


def 표저장(경로: Path, 제목줄, 행들, 문서제목=None, 빈줄=0):
    """행들을 저장하고 첫 자료 행의 번호를 돌려준다."""
    wb = Workbook()
    ws = wb.active
    if 문서제목:
        ws.append([문서제목])
    for _ in range(빈줄):
        ws.append([])
    # 빈 append는 줄을 건너뛰기만 하므로 위치를 직접 센다
    시작 = (1 if 문서제목 else 0) + 빈줄 + 1
    for j, v in enumerate(제목줄, 1):
        ws.cell(시작, j, v)
    for i, 행 in enumerate(행들, 1):
        for j, v in enumerate(행, 1):
            if v is not None:
                ws.cell(시작 + i, j, v)
    경로.parent.mkdir(parents=True, exist_ok=True)
    wb.save(경로)
    return 시작 + 1


def 정답저장(폴더: Path, 정답):
    """행 0은 파일 전체에 해당하는 문제다."""
    with open(폴더 / "정답표.csv", "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow(["파일", "행", "종류"])
        w.writerows(sorted(set(정답)))


def 받은폴더비우기(폴더: Path) -> Path:
    받은 = 폴더 / "받은파일"
    받은.mkdir(parents=True, exist_ok=True)
    for f in 받은.iterdir():
        f.unlink()
    return 받은
