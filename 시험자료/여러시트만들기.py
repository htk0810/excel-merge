"""여러 시트 시험 자료를 만든다. 여러 시트를 읽는 코드를 커밋해 고정한 뒤 처음 쓴 자료다.

지원금 규칙을 그대로 쓴다. 한 사람이 여러 마을을 맡아 파일 하나에 시트를 1~8장 넣은 모습이다.
실행: .venv/bin/python 시험자료/여러시트만들기.py
"""
import csv
import datetime as dt
import random

from openpyxl import Workbook, load_workbook

from 공통 import 날짜, 날짜표기, 받은폴더비우기, 사람이름, 숫자표기, 예시

r = random.Random(8)
폴더 = 예시 / "지원금_여러시트"
받은 = 받은폴더비우기(폴더)
담당 = ["김가온", "이나래", "박다온", "최라온", "정마루", "강바다", "조하늘"]   # 마지막 사람은 미제출
시트수 = [1, 2, 3, 4, 5, 8]
마을 = [a + "마을" for a in "솔숲 은하 물결 바람 구름 이슬 새벽 노을 단비 여울 두루 한울 미르 누리 시내 들꽃 가람 초롱 아침 서리 보람 샛별 너울".split()]
별칭 = {"마을": ["마을", "마을명"], "이름": ["이름", "성명", "세대주", "세대주명"], "생년월일": ["생년월일", "생일", "출생일"],
      "주소": ["주소", "거주지"], "가구원 수": ["가구원 수", "가구원수", "세대원수", "인원"],
      "지급액": ["지급액", "금액", "지원금액"], "신청일": ["신청일", "접수일", "신청일자"]}
열들 = list(별칭)

규칙 = load_workbook(예시 / "지원금" / "규칙.xlsx")
ws = 규칙["제출처"]
ws.delete_rows(2, ws.max_row)
for 이름 in 담당:
    ws.append([이름, 이름])
규칙.save(폴더 / "규칙.xlsx")

# 1. 시트마다 정상 자료와 행 오류를 정한다
시트들, 쓴사람, 남은마을 = {}, set(), iter(마을)
for 사람, 수 in zip(담당, 시트수):
    for _ in range(수):
        m = next(남은마을)
        행들 = []
        while len(행들) < r.randint(25, 40):
            누구 = (사람이름(r), 날짜(r, dt.date(1935, 1, 1), dt.date(2004, 12, 31)))
            if 누구 in 쓴사람:
                continue
            쓴사람.add(누구)
            n = r.randint(1, 6)
            행들.append({"마을": m, "이름": 누구[0], "생년월일": 누구[1], "주소": f"{m} {r.randint(1, 200)}번지",
                       "가구원 수": n, "지급액": n * 100000, "신청일": 날짜(r, dt.date(2026, 11, 2), dt.date(2026, 11, 30))})
        적은것 = [{**행, "생년월일": 날짜표기(r, 행["생년월일"]), "신청일": 날짜표기(r, 행["신청일"]),
                "가구원 수": 숫자표기(r, 행["가구원 수"]), "지급액": 숫자표기(r, 행["지급액"])} for 행 in 행들]
        오류 = dict(zip(r.sample(range(len(행들)), 4), ("빈칸", "숫자", "날짜", "계산")))
        for i, 종류 in 오류.items():
            행, 새 = 행들[i], 적은것[i]
            if 종류 == "빈칸":
                새[r.choice(["이름", "생년월일", "신청일"])] = r.choice([None, " "])
            elif 종류 == "숫자":
                새["가구원 수"] = r.choice([f"{행['가구원 수']}명", "셋", "4~5", "확인 중", f"{행['가구원 수']}(본인 포함)"])
            elif 종류 == "날짜":
                새["신청일"] = r.choice(["2026년 11월", f"11.{행['신청일'].day}", "2026-11-31", "지난주", f"{행['신청일'].day}/11/2026"])
            else:
                새["지급액"] = 행["지급액"] + r.choice([100000, -50000, 1000])
        시트들[사람, m] = (행들, 적은것, 오류)

# 2. 같은 사람을 두 시트에 넣는다. 절반은 같은 파일 안, 절반은 다른 파일이다
쓴자리 = set()


def 빈자리(곳):
    i = r.choice([i for i in range(len(시트들[곳][0])) if i not in 시트들[곳][2] and (곳, i) not in 쓴자리])
    쓴자리.add((곳, i))
    return i


for k in range(12):
    a, b = r.choice([(a, b) for a in 시트들 for b in 시트들 if a < b and (a[0] == b[0]) == (k % 2 == 0)])
    i, j = 빈자리(a), 빈자리(b)
    원 = 시트들[a][0][i]
    시트들[b][1][j]["이름"] = 원["이름"] if k % 3 else f"{원['이름'][0]} {원['이름'][1:]}"
    시트들[b][1][j]["생년월일"] = 날짜표기(r, 원["생년월일"])
중복자리 = set(쓴자리)

# 3. 시트마다 다른 모양으로 적는다
정답, 자료행 = [(담당[6], "", 0, "미제출")], 0
for 사람, 수 in zip(담당, 시트수):
    wb = Workbook()
    wb.remove(wb.active)
    파일 = f"지원금_{사람}.xlsx"
    if 수 in (3, 8):
        안내 = wb.create_sheet("작성 안내")
        for 줄 in (["지원금 명단 작성 안내"], ["1. 마을마다 시트를 하나씩 씁니다."], ["2. 신청일은 2026-11-02처럼 적습니다."]):
            안내.append(줄)
    모음 = []
    for 번째, 곳 in enumerate([x for x in 시트들 if x[0] == 사람]):
        행들, 적은것, 오류 = 시트들[곳]
        m = 곳[1]
        이름 = m if 번째 % 3 else f"{m}({len(행들)}명)"
        ws = wb.create_sheet(이름)
        순서 = r.sample(열들, 7)
        if 번째 % 4 == 2:
            순서.remove("주소")
        제목 = [r.choice(별칭[c]) for c in 순서]
        위 = r.choice([0, 0, 1, 2, 4])
        if 위:
            ws.cell(1, 1, f"{m} 지원금 신청 명단")
            if 위 > 1:
                ws.merge_cells("A1:D1")
        연번 = (수, 번째) in ((5, 1), (8, 6))   # 규칙에 없는 '연번' 열을 맨 앞에 둔 시트
        for j, v in enumerate((["연번"] if 연번 else []) + 제목, 1):
            ws.cell(위 + 1, j, v)
        for i, 새 in enumerate(적은것):
            for j, v in enumerate(([i + 1] if 연번 else []) + [새[c] for c in 순서], 1):
                if v is not None:
                    ws.cell(위 + 2 + i, j, v)
        끝 = 위 + 2 + len(적은것)
        if 번째 % 2:   # 시트마다 합계를 다르게 적는다
            말 = r.choice(["합계", "소 계", "총계", f"합계({len(행들)}명)"])
            ws.cell(끝, 1 + 순서.index("이름"), 말)
            ws.cell(끝, 1 + 순서.index("지급액") + 연번, sum(x["지급액"] for x in 행들))
        if (수, 번째) == (8, 3):   # 같은 마을 칸을 세로로 병합한 시트
            열 = 1 + 순서.index("마을")
            ws.merge_cells(start_row=위 + 2, end_row=위 + 5, start_column=열, end_column=열)
            정답.append((파일, 이름, 0, "못 합친 시트"))
        else:
            자료행 += len(적은것)
        if (수, 번째) == (4, 3):
            ws.sheet_state = "hidden"
        if 연번:
            정답.append((파일, 이름, 0, "시트"))
        if 수 == 2:
            정답.append((파일, 이름, 0, "겹침"))
            모음 += [[새[c] for c in 열들] for 새 in 적은것]
        for i, 종류 in 오류.items():
            정답.append((파일, 이름, 위 + 2 + i, 종류))
        for i in range(len(적은것)):
            if (곳, i) in 중복자리:
                정답.append((파일, 이름, 위 + 2 + i, "중복"))
    if 모음:   # 시트별 자료를 다시 모아 둔 시트
        ws = wb.create_sheet("전체")
        for 줄 in [열들, *모음]:
            ws.append(줄)
        자료행 += len(모음)
        정답.append((파일, "전체", 0, "겹침"))
    if 수 in (4, 5):
        wb.create_sheet("Sheet2")
    wb.save(받은 / 파일)

with open(폴더 / "정답표.csv", "w", newline="", encoding="utf-8-sig") as f:
    w = csv.writer(f)
    w.writerow(["파일", "시트", "행", "종류"])
    w.writerows(sorted(정답))
print(f"파일 {len(시트수)}개를 만들었습니다. 병합된 시트를 뺀 자료 행: {자료행}")
