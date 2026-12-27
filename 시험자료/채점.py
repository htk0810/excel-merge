"""가장 최근 결과를 정답표와 비교한다. 실행: .venv/bin/python 시험자료/채점.py 예시/지원금"""
import csv
import re
import sys
from collections import Counter, defaultdict
from pathlib import Path

from openpyxl import load_workbook

폴더 = Path(sys.argv[1])
결과 = sorted((폴더 / "결과").glob("????-??-??_*/취합결과.xlsx"))[-1].parent   # 점검결과.xlsx는 회차가 아니다
wb = load_workbook(결과 / "취합결과.xlsx")
with open(폴더 / "정답표.csv", encoding="utf-8-sig") as f:
    줄들 = list(csv.DictReader(f))
시트표 = "시트" in 줄들[0]   # 시트가 여럿인 자료만 정답표에 시트 칸이 있다


def 곳이름(파일, 시트):
    return f"{파일} [{시트}]" if 시트표 and 시트 else 파일


정답 = {(곳이름(r["파일"], r.get("시트")), int(r["행"]), r["종류"]) for r in 줄들}

파일정답 = {(a, k) for a, n, k in 정답 if n == 0}
전체확인 = {a for a, k in 파일정답 if k in ("파일", "시트", "겹침", "못 합친 시트")}   # 파일이나 시트 전체가 확인 대상이면 행 비율에서 뺀다
행정답 = {x for x in 정답 if x[1] and x[0] not in 전체확인}

찾음 = set()
for 종류, _, 파일, 시트, 번호, *_ in wb["확인 필요"].iter_rows(min_row=2, values_only=True):
    찾음 |= {(곳이름(파일, 시트), 번호, k) for k in 종류.split(", ")}
파일찾음 = {(a, k) for a, _, k in 찾음 if k in ("파일", "시트")}
for 곳, _, 파일, 상태, *_, 이유 in wb["제출 현황"].iter_rows(min_row=2, values_only=True):
    파일찾음 |= {(곳이름(파일, 시트), "못 합친 시트") for 시트 in re.findall(r"'([^']+)' 시트를 합치지 못했습니다", 이유 or "")}
    if 상태 in ("읽지 못함", "미제출"):
        파일찾음.add((파일 or 곳, 상태))
행찾음 = {x for x in 찾음 if x[0] not in {a for a, k in 파일찾음 if k in ("파일", "시트")} | 전체확인}

통과행 = {(곳이름(r[-3], r[-2]), r[-1]) for r in wb["취합"].iter_rows(min_row=2, values_only=True)}
통과곳, 확인곳 = {a for a, _ in 통과행}, defaultdict(set)
for a, n, k in 찾음:
    확인곳[a, n].add(k)
for 곳 in {a for a, k in 파일정답 if k == "겹침"}:   # 모아 둔 시트와 겹치면 빈칸 등으로 비교하지 못한 행 말고는 모두 중복이어야 한다
    if 곳 not in 통과곳 and any("중복" in 것 for (a, _), 것 in 확인곳.items() if a == 곳):
        파일찾음.add((곳, "겹침"))
채점행 = 통과행 | {(a, n) for a, n, _ in 행찾음}
문제행 = {(a, n) for a, n, _ in 행정답}
잘못잡음 = {(a, n) for a, n, _ in 행찾음} - 문제행

print(f"결과 폴더: {결과.name}")
print(f"심은 오류를 찾은 비율: {len(행정답 & 행찾음)}/{len(행정답)} = {len(행정답 & 행찾음) / len(행정답):.1%}")
print(f"정상 행을 잘못 잡은 비율: {len(잘못잡음)}/{len(채점행 - 문제행)} = {len(잘못잡음) / len(채점행 - 문제행):.1%}")
print(f"파일 단위 문제: {len(파일정답 & 파일찾음)}/{len(파일정답)} 찾음, 잘못 잡은 것 {len(파일찾음 - 파일정답)}개")
print("종류별:", ", ".join(f"{k} {sum(x[2] == k for x in 행정답 & 행찾음)}/{n}" for k, n in sorted(Counter(x[2] for x in 행정답).items())))
전체 = wb["취합"].max_row + wb["확인 필요"].max_row - 2
print(f"사람이 볼 행: 전체 {전체:,}행 중 {wb['확인 필요'].max_row - 1:,}행")
for 이름, 것 in (("놓친 것", sorted(행정답 - 행찾음) + sorted(파일정답 - 파일찾음)), ("잘못 잡은 것", sorted(잘못잡음) + sorted(파일찾음 - 파일정답))):
    for x in 것[:20]:
        print(f"  {이름}: {x}")
