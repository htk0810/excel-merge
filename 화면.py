"""브라우저 화면으로 엑셀을 취합한다. 이 컴퓨터에서만 접속할 수 있다.

    python 화면.py

파일을 놓으면 맞는 취합을 찾고(맞는취합), 처음 보는 양식이면 검사 내용을 제안하고(제안하기),
물어볼 것을 묻고(질문들), 답이 모이면 규칙과 파일을 저장해 취합한다(확정).
합치고 검사하는 일은 모두 취합.py가 한다. 자세한 동작은 docs/spec-쉬운화면.md에 있다.
"""
import contextlib
import copy
import datetime as dt
import hashlib
import io
import json
import math
import re
import secrets
import shutil
import sys
import threading
import unicodedata
import urllib.request
import webbrowser
from collections import Counter, defaultdict
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from itertools import combinations, permutations
from pathlib import Path
from urllib.parse import parse_qs, urlsplit

from openpyxl import load_workbook

import 취합 as m
from 취합 import 빈값, 안내오류, 정리

여기 = Path(__file__).resolve().parent
포트들 = range(8795, 8805)
최대크기 = 50 * 1024 * 1024
예시말 = ("예시", "견본", "샘플")
순번말 = {"연번", "순번", "번호", "no", "no."}   # 숫자지만 셈하는 값이 아니다
번호말 = re.compile(r"(번|번호|코드|아이디|id|code|no\.?)$", re.I)   # 사번, 품번처럼 하나를 가리키는 칸
화면행수, 고칠행수 = 200, 1000


def 예시시트(이름) -> bool:
    return any(말 in 정리(이름) for 말 in 예시말)


def 번호칸(이름) -> bool:
    이름 = 정리(이름)
    return bool(번호말.search(이름)) and 이름.casefold() not in 순번말


def 보기(v) -> str:
    """화면에 보여 줄 글자"""
    if v is None:
        return ""
    if isinstance(v, dt.datetime):
        return f"{v:%Y-%m-%d}" if v.time() == dt.time() else f"{v:%Y-%m-%d %H:%M}"
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return f"{int(v):,}" if float(v).is_integer() else f"{v:,}"
    return str(v)


# ── 처음 보는 양식 ─────────────────────────────────────────

def 제목줄찾기(ws):
    """앞 20줄에서 글자만 적힌 줄 가운데 칸이 가장 많은 첫 줄. (줄 번호, 열 이름들)"""
    후보 = []
    for n, 줄 in enumerate(ws.iter_rows(max_row=m.제목줄_찾을_범위, values_only=True), 1):
        값들 = [v for v in 줄 if not 빈값(v)]
        if len(값들) >= 2 and all(isinstance(v, str) for v in 값들):
            후보.append((n, 열이름들(줄)))
    return max(후보, key=lambda x: len(x[1])) if 후보 else None


def 열이름들(줄) -> list:
    이름들 = {}
    for v in 줄:
        if not 빈값(v):
            이름들.setdefault(정리(v), " ".join(unicodedata.normalize("NFC", str(v)).split()))
    return list(이름들.values())


def 모은행(책들: dict, 규: m.규칙) -> list:
    """제안의 근거로 쓸 행들. 비슷한 열 이름은 같은 열로 보고 센다(규칙에는 넣지 않는다)."""
    행들 = []
    for 값책, 식책 in 책들.values():
        for ws in 값책.worksheets:
            if 예시시트(ws.title) or m.시트비었음(ws) or not m.시트선택(ws.title, 규):
                continue
            제목 = m.시트제목(ws, 규)
            if 제목 is None or 제목.건너뜀:
                continue
            임시 = copy.deepcopy(규)
            for 모름 in 제목.모르는열.values():
                if 정리(모름) not in 규.별칭 and (추천 := m.열추천(모름, 제목, 규)):
                    임시.별칭.setdefault(정리(모름), 추천)
            행들 += [줄.원본 for 줄 in m.시트읽기(ws, 식책[ws.title], 임시).행들
                   if not any(정리(v).strip("()[]-※") in m.없음말 for v in 줄.원본.values())]
    return 행들


def 읽히나(v, 종류) -> bool:
    try:
        m.값바꾸기(v, 종류)
        return True
    except m.값문제:   # 요일만 틀린 날짜
        return True
    except ValueError:
        return False


def 종류고르기(값들: list) -> str:
    값들 = [v for v in 값들 if not 빈값(v)]
    절반 = len(값들) / 2
    날짜 = [v for v in 값들 if 읽히나(v, "날짜")]
    if 값들 and len(날짜) > 절반:   # 20261227처럼 숫자만 적힌 것은 번호일 수도 있다
        return "글자" if all(re.fullmatch(r"[0-9]+", str(v).strip()) for v in 날짜) else "날짜"
    if any(isinstance(v, str) and re.match(r"0[0-9]", v.strip()) for v in 값들):
        return "글자"
    return "숫자" if 값들 and sum(읽히나(v, "숫자") for v in 값들) > 절반 else "글자"


def 숫자로(v):
    try:
        return None if 빈값(v) else m.값바꾸기(v, "숫자")
    except ValueError:
        return None


def 계산세기(행들, 왼, 기호, 오른, 결과):
    """(맞은 행, 비교한 행). 0이나 1을 곱하거나 0을 더한 행은 우연히 맞을 수 있어 세지 않는다."""
    맞음 = 비교 = 0
    for 줄 in 행들:
        a, c = 줄.get(왼), 줄.get(결과)
        b = 오른 if isinstance(오른, (int, float)) else 줄.get(오른)
        if None in (a, b, c) or 0 in (a, b) or (기호 == "×" and 1 in (a, b)):
            continue
        비교 += 1
        맞음 += abs((a * b if 기호 == "×" else a + b) - c) < 1e-6
    return 맞음, 비교


def 계산찾기(행들: list, 숫자열: list) -> list:
    """[(왼쪽, 기호, 오른쪽, 결과 열)]. 셋 이상, 절반 넘게 맞는 식만 결과 열마다 하나씩 고른다."""
    행들 = 행들[:500]
    숫자열 = 숫자열[:20]
    후보 = []
    for 결과 in 숫자열:
        나머지 = [c for c in 숫자열 if c != 결과]
        식들 = [(왼, 기호, 오른, 결과) for 왼, 오른 in combinations(나머지, 2) for 기호 in ("×", "+")]
        for 왼 in 나머지:   # 가구원 수 × 100000처럼 정해진 수를 곱하는 식
            몫들 = Counter(줄[결과] / 줄[왼] for 줄 in 행들 if 줄.get(왼) and 줄.get(결과) and 줄[왼] != 1)
            if 몫들 and (몫 := 몫들.most_common(1)[0][0]) >= 2 and float(몫).is_integer():
                if len({줄[왼] for 줄 in 행들 if 줄.get(왼) and 줄.get(결과) == 줄[왼] * 몫}) >= 2:
                    식들.append((왼, "×", int(몫), 결과))
        점수 = []
        for 식 in 식들:
            맞음, 비교 = 계산세기(행들, *식)
            if 맞음 >= 3 and 맞음 * 2 > 비교:
                점수.append((맞음, isinstance(식[2], str), 식))
        if 점수:
            후보.append(max(점수, key=lambda x: x[:2]))
    return [식 for _, _, 식 in sorted(후보, key=lambda x: -x[0])[:3]]


def 숫자행들(행들, 종류표) -> list:
    return [{c: 숫자로(v) for c, v in 줄.items() if 종류표.get(c) == "숫자"} for 줄 in 행들]


def 계산보기(행들, 식들, 켬) -> list:
    답 = []
    for 식 in 식들:
        맞음, 비교 = 계산세기(행들, *식)
        답.append({"식": list(식), "켬": 켬, "근거": f"비교할 수 있는 {비교:,}행 중 {맞음:,}행이 맞습니다" if 비교 else "비교할 수 있는 행이 없습니다"})
    return 답


def 낱말들(이름) -> list:
    return [w for w in re.split(r"[\s_\-()\[\].,]+", Path(이름).stem) if w]


def 공통이름(이름들: list) -> str:
    낱말 = [낱말들(n) for n in 이름들]
    if len(낱말) == 1:
        return " ".join(낱말[0])
    return " ".join(w for w in 낱말[0] if not w.isdecimal() and all(w in 것 for 것 in 낱말[1:]))


def 곳이름들(이름들: list) -> dict:
    """'비품_총무팀'과 '비품_영업팀'이면 '총무팀', '영업팀'처럼 서로 다른 부분만 남긴다."""
    공통 = set.intersection(*(set(낱말들(n)) for n in 이름들)) if len(이름들) > 1 else set()
    return {n: " ".join(w for w in 낱말들(n) if w not in 공통) or Path(n).stem for n in 이름들}


def 제안하기(책들: dict, 제목줄=None) -> dict:
    후보 = [(이름, ws, 찾음) for 이름, (값책, _) in 책들.items() for ws in 값책.worksheets
          if not 예시시트(ws.title) and (찾음 := 제목줄찾기(ws))]
    if not 후보:
        raise 안내오류("열 이름이 적힌 줄을 찾지 못했습니다. 첫 줄에 품명, 수량처럼 칸 이름이 두 개 이상 적힌 엑셀인지 확인해 주세요.")
    흔함 = Counter(정리(c) for 값책, _ in 책들.values() for ws in 값책.worksheets if (찾음 := 제목줄찾기(ws)) for c in 찾음[1])
    # 다른 표와 칸 이름이 가장 많이 겹치는 표를 기준으로 삼아야 물어볼 것이 적다
    파일, ws, (번호, 이름들) = max(후보, key=lambda x: (sum(흔함[정리(c)] - 1 for c in x[2][1]), len(x[2][1])))
    if 제목줄:
        번호 = int(제목줄)
        이름들 = 열이름들(next(ws.iter_rows(min_row=번호, max_row=번호, values_only=True), ()))
        if len(이름들) < 2:
            raise 안내오류("그 줄에는 칸 이름이 두 개보다 적습니다. 다른 줄을 골라 주세요.")
    막힘 = [str(r) for r in ws.merged_cells.ranges if r.min_row <= 번호 <= r.max_row]
    규 = m.규칙([m.열규칙(c, "글자", False) for c in 이름들], {정리(c): c for c in 이름들})
    행들 = 모은행({파일: 책들[파일], **책들}, 규)   # 기준 파일의 행부터
    종류표 = {c: "글자" if 정리(c).casefold() in 순번말 or 번호칸(c) else 종류고르기([줄.get(c) for 줄 in 행들]) for c in 이름들}
    # 칸 이름을 다르게 적은 파일의 행은 그 칸을 셀 때 뺀다
    칸값 = {c: [줄[c] for 줄 in 행들 if c in 줄] for c in 이름들}
    채움 = {c: bool(값들) and sum(not 빈값(v) for v in 값들) >= len(값들) * 0.9 for c, 값들 in 칸값.items()}
    숫자 = 숫자행들(행들, 종류표)
    return {
        "이름": 공통이름(list(책들)), "행수": len(행들), "파일": 파일, "시트": ws.title, "제목줄": 번호,
        "막힘": f"제목 줄에 병합된 칸이 있어({', '.join(막힘[:3])}) 읽지 못합니다. 병합을 풀거나 다른 줄을 골라 주세요." if 막힘 else "",
        "열": [{"이름": c, "종류": 종류표[c], "필수": 채움[c]} for c in 이름들],
        "계산": 계산보기(숫자, 계산찾기(숫자, [c for c in 이름들 if 종류표[c] == "숫자"]), True),
        "보기": [[보기(줄.get(c)) for c in 이름들] for 줄 in 행들[:3]],
        "앞줄": [{"번호": n, "값": [보기(v) for v in 줄 if not 빈값(v)][:8]}
               for n, 줄 in enumerate(ws.iter_rows(max_row=10, values_only=True), 1)],
    }


def 겹친행(행들: list, 칸들) -> list:
    """칸들의 값이 모두 같은 행 번호 묶음"""
    묶음 = defaultdict(list)
    for i, 줄 in enumerate(행들):
        if all(값 := tuple(줄.get(c) for c in 칸들)):
            묶음[값].append(i)
    return [v for v in 묶음.values() if len(v) > 1]


def 중복기준찾기(행들: list, 열들: list) -> list:
    """[(칸들, 겹친 행 묶음)]. 나머지 칸이 다른 행까지 많이 겹치는 묶음은 행을 구분하지 못하는 것으로 본다."""
    가짓수 = {c.이름: len({줄[c.이름] for 줄 in 행들 if 줄.get(c.이름)}) for c in 열들}
    볼것 = [c for c in 열들 if 가짓수[c.이름] > 1 and 정리(c.이름).casefold() not in 순번말 and "," not in c.이름
           and sum(bool(줄.get(c.이름)) for 줄 in 행들) >= len(행들) * 0.9]
    볼것 = sorted(sorted(볼것, key=lambda c: -가짓수[c.이름])[:12], key=열들.index)   # 칸이 많아도 금방 끝나게 한다
    찾음 = []
    for 숫자도, 한도 in ((False, 0.04), (False, 0.08), (True, 0.04)):   # 숫자는 행을 가리키는 값이 아니어서 마지막에 본다
        for 수 in (1, 2, 3):
            for 칸들 in combinations([c.이름 for c in 볼것 if 숫자도 or c.종류 != "숫자"], 수):
                if any(set(것) <= set(칸들) for 것, _ in 찾음):
                    continue
                묶음들, 나머지, 다른행 = 겹친행(행들, 칸들), [c.이름 for c in 볼것 if c.이름 not in 칸들], 0
                for 첫, *뒤 in 묶음들:
                    for i in 뒤:
                        견줄것 = [c for c in 나머지 if 행들[첫].get(c) and 행들[i].get(c)]
                        다른행 += 2 * (sum(행들[첫][c] == 행들[i][c] for c in 견줄것) < len(견줄것) * 0.75)
                if 다른행 <= len(행들) * 한도:
                    찾음.append((칸들, 묶음들))
        if 찾음:
            break
    # 실제로 겹친 행이 있고, 번호나 코드가 많이 들고, 값이 여러 가지인 것부터
    찾음.sort(key=lambda x: (not x[1], -sum(map(번호칸, x[0])), -sum(math.log(가짓수[c]) for c in x[0])))
    답, 본것 = [], []
    for 칸들, 묶음들 in 찾음:   # 같은 행을 찾는 기준은 하나만 보여 준다
        행번호 = {i for v in 묶음들 for i in v}
        if 행번호 not in 본것:
            본것.append(행번호)
            답.append((칸들, 묶음들))
    return 답[:3]


# ── 규칙 파일 쓰기 ─────────────────────────────────────────

def 줄바꿔쓰기(ws, 줄들, 칸수):
    """제목 줄은 두고 아래를 새로 쓴다. 칸수 밖의 칸은 건드리지 않는다."""
    for 칸들 in ws.iter_rows(min_row=2, max_col=칸수):
        for 칸 in 칸들:
            칸.value = None
    for i, 줄 in enumerate(줄들, 2):
        for j, v in enumerate(줄, 1):
            칸 = ws.cell(i, j, v or None)
            if 칸.data_type == "f":
                칸.data_type = "s"


def 시트얻기(wb, 이름, 제목):
    if 이름 not in wb.sheetnames:
        m.시트쓰기(wb.create_sheet(이름), 제목, [])
    return wb[이름]


def 설정쓰기(경로: Path, 설정: dict):
    """화면에서 정한 검사 내용을 규칙 파일에 적는다. 달라진 시트만 고친다."""
    옛 = m.규칙읽기(경로)
    wb = load_workbook(경로)
    새열 = {c["이름"]: c for c in 설정["열"]}
    for 칸들 in wb["열"].iter_rows(min_row=2, max_col=4):
        if c := 새열.get(str(칸들[0].value or "").strip()):
            칸들[2].value, 칸들[3].value = c["종류"], "예" if c["필수"] else None
    계산 = [tuple(식) for 식 in 설정["계산"]]
    if 계산 != [tuple(식) for 식 in 옛.계산]:
        줄바꿔쓰기(시트얻기(wb, "계산", ["왼쪽 열", "기호", "오른쪽", "결과 열"]), 계산, 4)
    겹침 = [c for c in 설정["겹침"] if c]
    if len(옛.중복) <= 1:   # 여러 줄이면 규칙 파일에서만 고친다
        if 겹침 != (옛.중복[0] if 옛.중복 else []):
            줄바꿔쓰기(시트얻기(wb, "중복", ["함께 비교할 열"]), [[", ".join(겹침)]] if 겹침 else [], 1)
        if 겹침 != 옛.비교열:
            줄바꿔쓰기(시트얻기(wb, "재제출 비교", ["행을 식별할 열"]), [[c] for c in 겹침], 1)
    if "제출처" in 설정 and (새곳 := {곳.strip(): 담당.strip() for 곳, 담당 in 설정["제출처"] if 곳.strip()}) != 옛.제출처:
        ws = 시트얻기(wb, "제출처", ["제출처", "담당자", "이메일", "마감일"])
        연락 = {str(줄[0]).strip(): list(줄[2:4]) for 줄 in ws.iter_rows(min_row=2, max_col=4, values_only=True) if not 빈값(줄[0])}
        줄바꿔쓰기(ws, [[곳, 담당, *연락.get(곳, [None, None])] for 곳, 담당 in 새곳.items()], 4)
    확인하고교체(wb, 경로)


def 답쓰기(경로: Path, 별칭, 새열, 제외, 선택=(), 겹침=()):
    if not (별칭 or 새열 or 제외 or 선택 or 겹침):
        return
    wb = load_workbook(경로)
    for 이름 in 새열:   # 새 칸에도 같은 뜻의 이름이 붙을 수 있어 먼저 더한다
        끝칸추가(wb["열"], [이름, None, "글자", None])
    m.별칭쓰기(wb, 별칭)
    for 칸들 in wb["열"].iter_rows(min_row=2, max_col=4):
        if 칸들[0].value in 선택:
            칸들[3].value = None
    if 겹침:
        줄바꿔쓰기(시트얻기(wb, "중복", ["함께 비교할 열"]), [[", ".join(겹침)]], 1)
        줄바꿔쓰기(시트얻기(wb, "재제출 비교", ["행을 식별할 열"]), [[c] for c in 겹침], 1)
    for 이름 in 제외:
        끝칸추가(시트얻기(wb, "시트 선택", ["동작", "시트 이름 또는 패턴"]), ["제외", 이름])
    확인하고교체(wb, 경로)


def 끝칸추가(ws, 줄):
    n = max((칸.row for 칸들 in ws.iter_rows(max_col=len(줄)) for 칸 in 칸들 if not 빈값(칸.value)), default=1) + 1
    for j, v in enumerate(줄, 1):
        ws.cell(n, j, v)
        if ws.cell(n, j).data_type == "f":
            ws.cell(n, j).data_type = "s"


def 확인하고교체(wb, 경로: Path):
    """규칙으로 읽히는지 확인한 뒤에만 바꾼다."""
    임시 = 경로.with_name(".확인중.xlsx")
    try:
        wb.save(임시)
        m.규칙읽기(임시)
        try:
            임시.replace(경로)
        except PermissionError:
            raise 안내오류(f"엑셀에서 {경로.name}을 닫은 뒤 다시 눌러 주세요. 답은 그대로 남아 있습니다.")
    finally:
        임시.unlink(missing_ok=True)


# ── 결과 화면 ──────────────────────────────────────────────

def 결과정리(작업: str, 결과: Path, 요청: dict, 파일들: list, 규: m.규칙) -> dict:
    """결과 화면에 필요한 것을 모아 결과 폴더에 남긴다. 지난 취합도 이것으로 다시 연다."""
    바뀜, 소식 = 비교읽기(결과)
    짧은이름 = 곳이름들([f.이름 for f in 파일들 if not f.건너뜀])
    곳이름 = {f.이름: f.제출처 or 짧은이름.get(f.이름) or Path(f.이름).stem for f in 파일들}
    고칠, 통과 = [], []
    for f in 파일들:
        for 줄 in f.행들:
            칸 = {}
            for (종류, 대상), 이유 in 줄.문제대상.items():
                for 열 in ([대상[3]] if 종류 == "계산" else 대상 if isinstance(대상, tuple) else [대상] if 대상 else []):
                    칸.setdefault(열, 이유)
            이유들 = list(dict.fromkeys([*f.문제, *줄.시트문제, *(s for _, s in 줄.문제)]))
            한줄 = {"곳": 곳이름[f.이름], "위치": m.위치(줄, f.여러시트),
                   "값": [보기(줄.값.get(c.이름, 줄.원본.get(c.이름))) for c in 규.열],
                   "칸": [i for i, c in enumerate(규.열) if c.이름 in 칸], "이유": 이유들,
                   "바뀜": [[i, 바뀜[f.이름, f"{줄.시트} {줄.번호}행", c.이름]] for i, c in enumerate(규.열)
                          if (f.이름, f"{줄.시트} {줄.번호}행", c.이름) in 바뀜]}
            (고칠 if 이유들 else 통과).append(한줄)
    통과.sort(key=lambda 줄: not 줄["바뀜"])
    낸곳 = {f.제출처 for f in 파일들}
    알림 = [f"{f.이름}: {f.건너뜀}" for f in 파일들 if f.건너뜀]
    알림 += [f"{f.이름}: {s}" for f in 파일들 for s in f.시트문제]
    if 미제출 := [곳 for 곳 in 규.제출처 if 곳 not in 낸곳]:
        알림.append(f"아직 내지 않은 곳: {', '.join(미제출)}")
    작은알림 = [f"{f.이름}: {s.replace('시트 선택 규칙으로 제외', '합치지 않은 시트')}" for f in 파일들 for s in f.알림 if s.startswith(("시트 선택", "숨긴"))]
    # 예시 시트는 이번 파일에 없어도 이상한 일이 아니다
    작은알림 += [s for n, s in m.안맞는시트([t for f in 파일들 for t in f.모든시트], 규) if not 예시시트(dict(규.시트줄)[n])]
    내용 = {
        "작업": 작업, "회차": 결과.name, "열": [{"이름": c.이름, "종류": c.종류} for c in 규.열],
        "전체": len(고칠) + len(통과), "고칠": len(고칠), "못읽음": sum(bool(f.건너뜀) for f in 파일들),
        "행들": 고칠[:고칠행수] + 통과[:max(0, 화면행수 - len(고칠))],
        "알림": 알림, "작은알림": 작은알림,
        "글": [{"파일": 이름, "곳": 곳이름[이름],
               "담당": 규.제출처.get(next(f.제출처 for f in 파일들 if f.이름 == 이름), ""), "내용": 글.strip()} for 이름, 글 in 요청.items()],
        "소식": 소식,
    }
    (결과 / "화면.json").write_text(json.dumps(내용, ensure_ascii=False), encoding="utf-8")
    return 내용


def 비교읽기(결과: Path):
    """(값이 바뀐 칸, 알릴 소식). 비교하지 않은 회차면 소식이 없다."""
    wb = load_workbook(결과 / "취합결과.xlsx", read_only=True)
    try:
        줄들 = list(wb["재제출 비교"].iter_rows(min_row=2, max_col=9, values_only=True)) if "재제출 비교" in wb.sheetnames else []
    finally:
        wb.close()
    if not 줄들 or 줄들[0][0] != "비교 기준":
        return {}, None
    바뀜, 수, 목록 = {}, Counter(), []
    for 상태, 파일, 식별, 전곳, 뒤곳, 항목, 전, 뒤, 이유 in 줄들[1:]:
        수[상태] += 1
        if 상태 == "값 변경":
            바뀜[파일, 뒤곳, 항목] = 보기(전) or "빈칸"
        elif 상태 == "열 사라짐":
            목록.append(f"{파일}: 고친 파일에 ‘{항목}’ 열이 없습니다({전}). 보낸 분에게 확인해 주세요.")
        elif 상태 == "삭제 행":
            목록.append(f"{파일}: 전에 있던 {식별}({전곳})이 빠졌습니다.")
        elif 상태 == "추가 행":
            목록.append(f"{파일}: {식별}({뒤곳})이 새로 들어왔습니다.")
        elif 상태 == "비교 불가" and not 식별 and 이유 and "같은 이름의 파일" not in 이유:
            목록.append(f"{파일}: 비교하지 못한 곳이 있습니다. {이유}.")
    if len(목록) > 10:
        목록 = [*목록[:10], f"그 밖에 {len(목록) - 10}건은 엑셀의 ‘재제출 비교’ 시트에 있습니다."]
    return 바뀜, {"해결": 수["해결된 오류"], "새오류": 수["새 오류"], "목록": 목록}


# ── 진행 ───────────────────────────────────────────────────

class 대기:
    """놓은 파일을 취합이 끝날 때까지 담아 두는 곳. 여기까지는 작업 폴더를 바꾸지 않는다."""

    def __init__(self, 바탕: Path):
        self.폴더 = 바탕 / secrets.token_hex(8)
        self.파일들 = self.폴더 / "파일"
        self.파일들.mkdir(parents=True)
        self.책들, self.못연 = {}, {}

    def 넣기(self, 이름: str, 내용: bytes):
        이름 = re.sub(r'[\x00-\x1f:*?"<>|]', "", re.split(r"[/\\]", unicodedata.normalize("NFC", 이름))[-1]).strip().lstrip(".")
        if not 이름 or 이름.startswith("~$"):
            return
        경로, n = self.파일들 / 이름, 2
        while 경로.exists():
            경로, n = self.파일들 / f"{Path(이름).stem} ({n}){Path(이름).suffix}", n + 1
        경로.write_bytes(내용)

    def 읽기(self):
        for p in m.받은파일목록(self.파일들):
            이름 = unicodedata.normalize("NFC", p.name)
            if 이름 not in self.책들 and 이름 not in self.못연:
                try:
                    self.책들[이름] = m.파일열기(p)
                except 안내오류 as e:
                    self.못연[이름] = str(e)
        return self.책들


class 화면서버:
    def __init__(self, 바탕: Path, 예시: Path = 여기 / "예시" / "처음해보기"):
        self.바탕, self.예시 = 바탕, 예시
        self.표, self.잠금, self.대기들 = secrets.token_urlsafe(24), threading.Lock(), {}
        self.대기곳 = 바탕 / ".대기"
        shutil.rmtree(self.대기곳, ignore_errors=True)   # 지난번에 끝내지 못하고 남은 사본

    def 작업들(self) -> dict:
        if not self.바탕.is_dir():
            return {}
        return {unicodedata.normalize("NFC", p.name): p for p in sorted(self.바탕.iterdir())
                if not p.name.startswith(".") and (p / "규칙.xlsx").is_file()}

    def 작업폴더(self, 이름) -> Path:
        if 이름 not in (작업들 := self.작업들()):
            raise 안내오류("그 취합을 찾지 못했습니다. 처음 화면에서 다시 시작해 주세요.")
        return 작업들[이름]

    def 올리기(self, 번호, 이름, 내용) -> dict:
        if 번호 not in self.대기들:
            새것 = 대기(self.대기곳)
            번호 = 새것.폴더.name
            self.대기들[번호] = 새것
        self.대기들[번호].넣기(이름, 내용)
        return {"대기": 번호}

    def 버리기(self, d) -> dict:
        if 것 := self.대기들.pop(d.get("대기"), None):
            shutil.rmtree(것.폴더, ignore_errors=True)
        return {}

    def 예시넣기(self, d) -> dict:
        번호 = None
        for p in m.받은파일목록(self.예시 / ("고친파일" if d.get("고친") else "받은파일")):
            번호 = self.올리기(번호, p.name, p.read_bytes())["대기"]
        return {"대기": 번호}

    def 홈(self, _) -> dict:
        지난 = []
        for 이름, 폴더 in self.작업들().items():
            if (최근 := m.지난결과(폴더 / "결과")) and (최근 / "화면.json").is_file():
                지난.append({"작업": 이름, "회차": 최근.name})
        return {"지난": sorted(지난, key=lambda x: x["회차"], reverse=True)[:3]}

    def 결과보기(self, d) -> dict:
        최근 = m.지난결과(self.작업폴더(d["작업"]) / "결과")
        if not 최근 or not (최근 / "화면.json").is_file():
            raise 안내오류("그 취합의 결과를 찾지 못했습니다.")
        return {"화면": "받기", "결과": {**json.loads((최근 / "화면.json").read_text(encoding="utf-8")), "작업": d["작업"]}}

    def 엑셀열기(self, d) -> dict:
        최근 = m.지난결과(self.작업폴더(d["작업"]) / "결과")
        if not 최근:
            raise 안내오류("결과 파일을 찾지 못했습니다.")
        m.열기(최근 / "취합결과.xlsx")
        return {}

    # ── 파일을 놓은 뒤 ──

    def 맞는취합(self, 책들) -> list:
        점수 = {}
        for 이름, 폴더 in self.작업들().items():
            try:
                규 = m.규칙읽기(폴더 / "규칙.xlsx")
            except 안내오류:
                continue
            수 = sum(any((t := m.시트제목(ws, 규)) and not t.건너뜀 for ws in 값책.worksheets if m.시트선택(ws.title, 규))
                    for 값책, _ in 책들.values())
            if 수:
                점수[이름] = 수
        return [이름 for 이름, 수 in 점수.items() if 수 == max(점수.values())]

    def 진행(self, d) -> dict:
        """지금까지의 답으로 다음 화면을 정한다. 물을 것이 없으면 취합한다."""
        if not (것 := self.대기들.get(d.get("대기"))):
            raise 안내오류("놓은 파일을 찾지 못했습니다. 파일을 다시 놓아 주세요.")
        책들, 작업, 설정, 더하기 = 것.읽기(), d.get("작업"), d.get("설정"), bool(d.get("더하기"))
        if not 책들 and not 더하기:
            raise 안내오류("읽을 수 있는 엑셀이 없습니다.\n" + "\n".join(f"{이름}: {이유}" for 이름, 이유 in 것.못연.items()))
        if not 작업 and not 설정:
            후보 = [] if d.get("새양식") else self.맞는취합(책들)
            if len(후보) > 1:
                return {"화면": "고르기", "후보": 후보}
            if not 후보:
                제안 = 제안하기(책들, d.get("제목줄"))
                제안["이름"] = self.빈이름(제안["이름"])
                return {"화면": "새양식", "제안": 제안}
            작업 = 후보[0]
        if 설정:
            폴더 = 것.폴더 / "새작업"
            설정 = {**설정, "이름": self.새이름(설정.get("이름"))}
            shutil.rmtree(폴더, ignore_errors=True)
            with contextlib.redirect_stdout(io.StringIO()):   # 초안 명령의 안내문은 화면에서 쓰지 않는다
                m.초안저장(("", 0, [c["이름"] for c in 설정["열"]], []), 폴더)
            설정쓰기(폴더 / "규칙.xlsx", 설정)
        else:
            폴더 = self.작업폴더(작업)
        규 = m.규칙읽기(폴더 / "규칙.xlsx")
        질문, 남음, 바꿀것 = self.질문들(것, 폴더, 규, d.get("답") or {}, 더하기, bool(설정))
        if 질문:
            return {"화면": "묻기", "작업": 작업, "질문": 질문, "남음": 남음}
        if 설정:
            결과 = self.새로저장(것, 폴더, 설정["이름"], 바꿀것)
        else:
            결과 = self.확정(것, 폴더, 작업, 바꿀것, 더하기)
        self.버리기(d)
        return {"화면": "받기", "결과": 결과}

    def 빈이름(self, 이름) -> str:
        """이미 있는 이름이면 뒤에 번호를 붙여 제안한다."""
        있는것 = {정리(v).casefold() for v in self.작업들()}
        번호 = next(n for n in range(1, 10000) if n == 1 and 정리(이름).casefold() not in 있는것 or n > 1 and 정리(f"{이름}{n}").casefold() not in 있는것)
        return 이름 if 번호 == 1 or not 이름 else f"{이름} {번호}"

    def 새이름(self, 이름) -> str:
        이름 = unicodedata.normalize("NFC", 이름 or "").strip()
        if not 이름:
            raise 안내오류("이 취합의 이름을 적어 주세요.")
        if 이름.startswith(".") or 이름.endswith(".") or len(이름) > 60 or re.search(r'[/\\:*?"<>|\x00-\x1f]', 이름):
            raise 안내오류('취합 이름에 / \\ : * ? " < > | 는 쓸 수 없고, 점으로 시작하거나 끝날 수 없습니다. 60자까지 적을 수 있습니다.')
        if self.바탕.is_dir() and 정리(이름).casefold() in {정리(p.name).casefold() for p in self.바탕.iterdir()}:
            raise 안내오류(f"‘{이름}’은(는) 이미 있는 이름입니다. 다른 이름을 적어 주세요.")
        return 이름

    def 질문들(self, 것: 대기, 폴더: Path, 규: m.규칙, 답: dict, 더하기=False, 새양식=False):
        """(다음 질문, 남은 질문 수, 답을 모아 바꿀 것). 답은 규의 사본에만 적용해 본다."""
        규 = copy.deepcopy(규)
        질문, 이름바꿈, 별칭, 새열, 제외, 선택, 겹침, 함께 = [], {}, defaultdict(list), [], [], [], [], self.함께읽기(폴더)
        if 더하기:
            있는것 = [unicodedata.normalize("NFC", p.name) for p in m.받은파일목록(폴더 / "받은파일")]
            for 이름 in [*것.책들, *것.못연]:
                비슷 = [v for v in 있는것 if v != 이름 and 정리(Path(v).stem) in 정리(Path(이름).stem) and Path(v).suffix == Path(이름).suffix]
                if 이름 in 있는것 or not 비슷:
                    continue
                키, 옛 = f"수정본:{이름}", max(비슷, key=len)
                if 답.get(키) == "네":
                    이름바꿈[이름] = 옛
                elif 키 not in 답:
                    질문.append({"키": 키, "종류": "수정본", "파일": 이름, "옛": 옛})

        시트들 = [(이름, ws) for 이름, (값책, _) in 것.책들.items() for ws in 값책.worksheets
                if m.시트선택(ws.title, 규) and not m.시트비었음(ws)]
        def 읽기():
            return [(이름, ws, 제목) for 이름, ws in 시트들 if m.시트선택(ws.title, 규) and (제목 := m.시트제목(ws, 규)) and not 제목.건너뜀]

        def 못읽은():
            """이름이 맞는 칸이 적어 읽지 못한 시트. 짝을 지으면 읽힐 수도 있다."""
            return [(이름, ws, 제목) for 이름, ws in 시트들 if m.시트선택(ws.title, 규) and not 예시시트(ws.title)
                    and ((t := m.시트제목(ws, 규)) is None or t.건너뜀 == m.제목줄없음) and (제목 := 제목추측(ws, 규))]

        for 이름, ws, 제목 in 읽기():
            글자 = m.시트글자(ws.title)
            키 = f"시트:{글자}"
            if not 예시시트(ws.title) or 글자 in 함께 or any(q["키"] == 키 for q in 질문):
                continue
            if 답.get(키) == "빼기":
                if 글자 not in map(m.시트글자, 제외):
                    제외.append(re.sub(r"([*?\[])", r"[\1]", ws.title))
            elif 답.get(키) == "함께":
                함께.add(글자)
            else:
                질문.append({"키": 키, "종류": "시트", "시트": ws.title, "파일": 이름, "열": list(제목.자리), "줄들": 표본(ws, 제목, 제목.자리)})
        규.시트제외 += [m.시트글자(v) for v in 제외]

        if not 질문:
            읽힘, 목록 = self.칸이름맞추기(읽기, 못읽은, 규, 답, 별칭, 새열)
            if 목록:
                열값 = {c.이름: 표본값(읽힘, c.이름) for c in 규.열}
                질문.append({"종류": "칸이름", "목록": 목록, "열값": 열값, "새칸": 새열})
        if 새양식 and not 질문:
            빠짐 = []   # 미리 고른 '꼭 적기'가 일부 파일에는 아예 없는 칸일 수 있다
            for c in 규.열:
                없는곳 = list(dict.fromkeys(이름 for 이름, _, 제목 in 읽힘 if c.이름 not in 제목.자리))
                키 = f"빠짐:{정리(c.이름)}"
                if c.필수 and 없는곳:
                    빠짐.append({"키": 키, "열": c.이름, "파일": 없는곳[0], "파일수": len(없는곳)})
                    if 답.get(키) == "비움":
                        선택.append(c.이름)
            if isinstance(답.get("중복"), list):
                겹침 = [c.이름 for c in 규.열 if c.이름 in 답["중복"] and "," not in c.이름]
            else:
                질문.append({"종류": "마지막", "빠짐": 빠짐, "모두": len({이름 for 이름, *_ in 읽힘}), **self.중복묻기(것, 읽힘, 규)})
        return (질문[0] if 질문 else None), len(질문), {"이름바꿈": 이름바꿈, "별칭": 별칭, "새열": 새열, "제외": 제외, "선택": 선택, "겹침": 겹침, "함께": 함께}

    @staticmethod
    def 칸이름맞추기(읽기, 못읽은, 규: m.규칙, 답: dict, 별칭, 새열):
        """(읽힌 시트들, 물어볼 이름들). 답은 규에 적용한다. 답이 없으면 짝을 임시로 넣어 가며 찾는다.
        짝을 넣어야 읽히는 시트가 있고, 짝이 정해질수록 남은 이름의 짝도 좁혀지기 때문이다."""
        def 모르는것(시트들):
            모름 = {}
            for 이름, ws, 제목 in 시트들:
                for 자리, 열 in 제목.모르는열.items():
                    if 정리(열) not in 규.별칭:
                        모름.setdefault(정리(열), (열, []))[1].append((이름, ws, 제목, 자리))
            return 모름

        def 답적용():
            for 글자, (열, 곳들) in 모르는것([*읽기(), *못읽은()]).items():
                고름, 적을이름 = 답.get(f"열:{글자}"), " ".join(unicodedata.normalize("NFC", 열).split())
                if 고름 == "새칸":
                    새열.append(적을이름)
                    규.열.append(m.열규칙(적을이름, "글자", False))
                    규.별칭[글자] = 적을이름
                    return True
                if isinstance(고름, dict) and any(c.이름 == 고름.get("열") for c in 규.열) and "," not in 열:
                    for 이름, ws, 제목, _ in 곳들:   # 한 파일의 두 이름이 같은 칸을 고르지 않았는지 하나씩 본다
                        if (j := 제목.자리.get(고름["열"])) is not None:
                            다른 = " ".join(str(ws.cell(제목.번호, j + 1).value).split())
                            raise 안내오류(f"{이름}에는 ‘{다른}’ 칸과 ‘{적을이름}’ 칸이 따로 있어 둘 다 ‘{고름['열']}’ 칸으로 볼 수 없습니다. 하나는 다른 칸이나 새로운 칸으로 골라 주세요.")
                    별칭[고름["열"]].append(적을이름)
                    규.별칭[글자] = 고름["열"]
                    return True
            return False

        def 짝하나(시트들):
            """짝을 하나 찾아 임시로 넣는다."""
            남은것 = {글자: x for 글자, x in 모르는것(시트들()).items() if 답.get(f"열:{글자}") != "모름"}
            for 약한근거 in (False, True):
                for 글자, (열, 곳들) in 남은것.items():
                    if "," not in 열 and (추천 := 추천하기(열, 곳들, 규, 읽기(), 값모음, 약한근거)):
                        목록[글자] = 칸묻기(글자, 열, 곳들, 추천, 약한근거)
                        규.별칭[글자] = 추천
                        값모음.clear()   # 새로 짝지은 파일의 값도 견주는 데 쓴다
                        return True
            return False

        목록, 값모음 = {}, {}
        while 답적용():
            pass
        본것 = set()
        while True:
            while 짝하나(읽기):
                pass
            # 이름이 절반 넘게 다른 시트는 따로 짝지어 보고, 그렇게 해서 읽히는 것만 받아들인다
            볼것 = next(((이름, ws) for 이름, ws, _ in 못읽은() if (이름, ws.title) not in 본것), None)
            if not 볼것:
                break
            이름, ws = 볼것
            본것.add((이름, ws.title))
            옛별칭, 옛목록 = dict(규.별칭), dict(목록)
            while 짝하나(lambda: [x for x in 못읽은() if x[1] is ws]):
                pass
            if not any(x[1] is ws for x in 읽기()):
                규.별칭, 목록 = 옛별칭, 옛목록
                값모음.clear()
        읽힘 = 읽기()
        for 글자, (열, 곳들) in 모르는것(읽힘).items():
            if 답.get(f"열:{글자}") != "모름":
                목록[글자] = 칸묻기(글자, 열, 곳들, None, True)
        for 글자, x in 목록.items():   # 짝을 임시로 넣은 이름은 다른 칸으로 바꿀 수 있게, 원래 이름이 있는 칸만 뺀다
            있음 = {열 for _, ws, 제목 in 읽힘 if 글자 in (줄 := [정리(칸.value) for 칸 in ws[제목.번호]])
                  for 글 in 줄 if 글 not in 목록 and (열 := 규.별칭.get(글))}
            x["후보"] = [c.이름 for c in 규.열 if c.이름 not in 있음] if "," not in x["열"] else []
        return 읽힘, sorted(목록.values(), key=lambda x: (x["추천"] is not None, not x["확인"]))

    @staticmethod
    def 중복묻기(것: 대기, 읽힘, 규: m.규칙) -> dict:
        행들, 원래, 곳 = [], [], 곳이름들(list(dict.fromkeys(파일 for 파일, *_ in 읽힘)))
        for 파일, ws, _ in 읽힘:
            for 줄 in m.시트읽기(ws, 것.책들[파일][1][ws.title], 규).행들:
                행들.append({c.이름: 견줄글(줄.원본.get(c.이름), c.종류) for c in 규.열})
                원래.append((f"{곳[파일]} {줄.번호}행", 줄.원본))
        열들 = [c.이름 for c in 규.열]
        return {"행수": len(행들), "열": 열들, "기준들": [
            {"칸": list(칸들), "겹침": sum(map(len, 묶음들)),
             "줄들": [[원래[i][0], *(보기(원래[i][1].get(c)) for c in 열들)] for i in (묶음들[0][:2] if 묶음들 else [])]}
            for 칸들, 묶음들 in 중복기준찾기(행들, 규.열)]}

    @staticmethod
    def 함께읽기(폴더: Path) -> set:
        try:
            return set(json.loads((폴더 / "화면답.json").read_text(encoding="utf-8"))["함께합칠시트"])
        except (OSError, ValueError, KeyError, TypeError):
            return set()

    @staticmethod
    def 답남기기(폴더: Path, 바꿀것):
        답쓰기(폴더 / "규칙.xlsx", 바꿀것["별칭"], 바꿀것["새열"], 바꿀것["제외"], 바꿀것["선택"], 바꿀것["겹침"])
        if 바꿀것["함께"]:
            (폴더 / "화면답.json").write_text(json.dumps({"함께합칠시트": sorted(바꿀것["함께"])}, ensure_ascii=False), encoding="utf-8")

    def 취합하고정리(self, 폴더, 작업, 새회차=False) -> dict:
        결과, _, 요청, 파일들 = m.취합(폴더, 새회차)
        try:
            return 결과정리(작업, 결과, 요청, 파일들, m.규칙읽기(폴더 / "규칙.xlsx"))
        except BaseException:
            shutil.rmtree(결과, ignore_errors=True)
            raise

    def 새로저장(self, 것: 대기, 폴더: Path, 이름: str, 바꿀것) -> dict:
        """대기하는 곳에서 끝까지 만든 뒤 통째로 옮긴다. 중간에 실패하면 작업 폴더가 생기지 않는다."""
        self.답남기기(폴더, 바꿀것)
        for p in m.받은파일목록(것.파일들):
            shutil.copy2(p, 폴더 / "받은파일" / p.name)
        결과 = self.취합하고정리(폴더, 이름, 새회차=True)
        폴더.rename(self.바탕 / 이름)
        return 결과

    def 확정(self, 것: 대기, 폴더: Path, 작업: str, 바꿀것, 더하기: bool) -> dict:
        """실패하면 옮긴 파일과 규칙을 되돌린다. 전에 받은 파일은 지우지 않고 지난파일로 옮긴다."""
        받은, 규칙경로, 답경로 = 폴더 / "받은파일", 폴더 / "규칙.xlsx", 폴더 / "화면답.json"
        옛규칙, 옛답 = 규칙경로.read_bytes(), 답경로.read_bytes() if 답경로.exists() else None
        지난, n = 폴더 / "지난파일" / f"{dt.datetime.now():%Y-%m-%d_%H%M%S}", 2
        while 지난.exists():
            지난, n = 지난.with_name(f"{지난.name.split('_')[0]}_{지난.name.split('_')[1]}_{n}"), n + 1
        받은.mkdir(exist_ok=True)
        있던것 = {unicodedata.normalize("NFC", p.name): p for p in m.받은파일목록(받은)}
        넣을것 = {}   # 받은파일에 둘 이름 → 놓은 파일
        for p in m.받은파일목록(것.파일들):
            이름 = unicodedata.normalize("NFC", p.name)
            넣을것[바꿀것["이름바꿈"].get(이름, 이름)] = p
        나갈것 = [p for 이름, p in 있던것.items() if not 더하기 or 이름 in 넣을것]
        옮긴것, 넣은것 = [], []
        try:
            if 나갈것:
                지난.mkdir(parents=True)
            for p in 나갈것:
                try:
                    p.rename(지난 / p.name)
                except PermissionError:
                    raise 안내오류(f"엑셀에서 {p.name}을 닫은 뒤 다시 눌러 주세요. 답은 그대로 남아 있습니다.")
                옮긴것.append((p, 지난 / p.name))
            for 이름, p in 넣을것.items():
                넣은것.append(받은 / 이름)
                shutil.copy2(p, 받은 / 이름)
            self.답남기기(폴더, 바꿀것)
            return self.취합하고정리(폴더, 작업, 새회차=not 더하기)
        except BaseException:
            for 곳 in 넣은것:
                곳.unlink(missing_ok=True)
            for 원래, 지금 in 옮긴것:
                지금.rename(원래)
            if 지난.is_dir() and not any(지난.iterdir()):
                지난.rmdir()
            규칙경로.write_bytes(옛규칙)
            답경로.unlink(missing_ok=True) if 옛답 is None else 답경로.write_bytes(옛답)
            raise

    # ── 검사 방법 바꾸기 ──

    def 규칙보기(self, d) -> dict:
        폴더 = self.작업폴더(d["작업"])
        규 = m.규칙읽기(폴더 / "규칙.xlsx")
        책들 = {}
        for p in m.받은파일목록(폴더 / "받은파일"):
            try:
                책들[unicodedata.normalize("NFC", p.name)] = m.파일열기(p)
            except 안내오류:
                pass
        행들 = 모은행(책들, 규)
        숫자 = 숫자행들(행들, {c.이름: c.종류 for c in 규.열})
        있는식 = [tuple(식) for 식 in 규.계산]
        더 = [식 for 식 in 계산찾기(숫자, [c.이름 for c in 규.열 if c.종류 == "숫자"]) if 식[3] not in {x[3] for x in 있는식}]
        return {"화면": "규칙", "작업": d["작업"], "제안": {
            "이름": d["작업"], "행수": len(행들), "막힘": "", "앞줄": [],
            "열": [{"이름": c.이름, "종류": c.종류, "필수": c.필수} for c in 규.열],
            "계산": 계산보기(숫자, 있는식, True) + 계산보기(숫자, 더, False),
            "겹침": 규.중복[0] if 규.중복 else [], "겹침여럿": len(규.중복) > 1,
            "보기": [[보기(줄.get(c.이름)) for c in 규.열] for 줄 in 행들[:3]],
            "제출처": [[곳, 담당] for 곳, 담당 in 규.제출처.items()]}}

    def 규칙저장(self, d) -> dict:
        폴더 = self.작업폴더(d["작업"])
        경로 = 폴더 / "규칙.xlsx"
        옛 = 경로.read_bytes()
        설정쓰기(경로, d["설정"])
        try:
            return {"화면": "받기", "결과": self.취합하고정리(폴더, d["작업"])}
        except BaseException:
            경로.write_bytes(옛)
            raise


def 자료줄(ws, 제목):
    for 줄 in ws.iter_rows(min_row=제목.번호 + 1, values_only=True):
        if any(not 빈값(v) for v in 줄):
            yield 줄


def 표본(ws, 제목, 자리들: dict, 수=2) -> list:
    답 = []
    for 줄 in 자료줄(ws, 제목):
        답.append([보기(줄[j]) for j in 자리들.values()])
        if len(답) == 수:
            break
    return 답


def 제목추측(ws, 규: m.규칙):
    """아는 칸 이름이 적은 시트의 제목 줄. 칸 수가 규칙의 절반이 안 되면 다른 표로 본다."""
    if not (찾음 := 제목줄찾기(ws)) or len(찾음[1]) * 2 <= len(규.열):
        return None
    자리, 모름 = {}, {}
    for j, v in enumerate(next(ws.iter_rows(min_row=찾음[0], max_row=찾음[0], values_only=True))):
        if (이름 := 규.별칭.get(정리(v))) and 이름 not in 자리:
            자리[이름] = j
        elif not 빈값(v):
            모름[j] = str(v).strip()
    return m.제목분석(찾음[0], 자리, 모름, [], [])


def 추천하기(열, 곳들: list, 규: m.규칙, 읽힘, 값모음: dict, 약한근거: bool):
    """적힌 값의 종류가 같은 칸에서 짝을 찾는다. 약한 근거는 값의 모양이 닮은 것과 하나만 남은 것이다."""
    값들 = [줄[자리] for _, ws, 제목, 자리 in 곳들[:5] for 줄, _ in zip(자료줄(ws, 제목), range(50)) if 자리 < len(줄) and not 빈값(줄[자리])]
    종류 = "글자" if 번호칸(열) else 종류고르기(값들)
    맞는것 = [c for c in 규.열 if c.종류 == 종류 and all(c.이름 not in 제목.자리 for _, _, 제목, _ in 곳들)]
    if not 맞는것 or not 값들:
        return None
    for c in 규.열:
        if c.이름 not in 값모음:
            값모음[c.이름] = 칸값들(읽힘, c.이름)
    크기차 = {}
    if 종류 == "숫자":
        if (식짝 := 계산으로짝찾기(열, 곳들, 규)) is not None:
            맞는것 = [c for c in 맞는것 if c.이름 in 식짝]   # 계산이 맞지 않는 짝은 이름이 비슷해도 버린다
            if len(식짝) == 1 and 맞는것:
                return 맞는것[0].이름
        크기차 = {c.이름: abs(크기(값들) - 크기(값모음[c.이름])) for c in 맞는것}
        if not 약한근거:
            맞는것 = [c for c in 맞는것 if 크기차[c.이름] <= 1]   # 열 배 넘게 다르면 이름만 보고 짝짓지 않는다
    if not 약한근거:
        뺄것 = {c.이름: 0 for c in 규.열 if c not in 맞는것}
        return m.열추천(열, m.제목분석(0, 뺄것, {}, [], []), 규)
    if 종류 == "글자":
        점수 = sorted(((닮음(값들, 값모음[c.이름]), c.이름) for c in 맞는것), reverse=True)
        if 점수[0][0] >= 0.6 and (len(점수) == 1 or 점수[0][0] - 점수[1][0] >= 0.3):
            return 점수[0][1]
    if 종류 == "숫자" and len(맞는것) > 1:
        첫, 둘 = sorted(맞는것, key=lambda c: 크기차[c.이름])[:2]
        if 크기차[첫.이름] <= 0.5 and 크기차[둘.이름] >= 크기차[첫.이름] + 1:
            return 첫.이름
    모르는수 = max(sum(종류고르기([줄[j] for 줄, _ in zip(자료줄(ws, 제목), range(50)) if j < len(줄)]) == 종류
                  for j, 이름 in 제목.모르는열.items() if 정리(이름) not in 규.별칭) for _, ws, 제목, _ in 곳들)
    return 맞는것[0].이름 if len(맞는것) == 1 and 모르는수 == 1 else None


def 계산으로짝찾기(열, 곳들: list, 규: m.규칙):
    """이 칸을 어디에 넣어야 규칙의 계산이 맞는지 본다. 맞는 칸들의 집합이고, 알 수 없으면 None이다."""
    for _, ws, 제목, 자리 in 곳들[:3]:
        줄들 = [[숫자로(v) for v in 줄] for 줄, _ in zip(자료줄(ws, 제목), range(30))]
        빈숫자 = [j for j, 이름 in 제목.모르는열.items() if 정리(이름) not in 규.별칭 and sum(j < len(줄) and 줄[j] is not None for 줄 in 줄들) * 2 > len(줄들)]
        for 왼, 기호, 오른, 결과 in 규.계산:
            식칸 = [c for c in (왼, 오른, 결과) if isinstance(c, str)]
            없음 = [c for c in 식칸 if c not in 제목.자리]
            if not 없음 or len(빈숫자) > 8:
                continue
            가능 = defaultdict(set)
            for 고른 in permutations(빈숫자, len(없음)):
                칸 = {**{c: 제목.자리[c] for c in 식칸 if c in 제목.자리}, **dict(zip(없음, 고른))}
                맞음, 비교 = 계산세기([{c: 줄[j] if j < len(줄) else None for c, j in 칸.items()} for 줄 in 줄들], 왼, 기호, 오른, 결과)
                if 맞음 >= 3 and 맞음 * 2 > 비교:
                    for c, j in zip(없음, 고른):
                        가능[j].add(c)
            if 자리 in 가능:
                return 가능[자리]
    return None


def 크기(값들) -> float:
    """숫자들의 가운데 값이 몇 자리인지. 0과 읽지 못한 값은 뺀다."""
    수 = sorted(abs(n) for v in 값들 if (n := 숫자로(v)))
    return math.log10(수[len(수) // 2]) if 수 else 0


def 칸값들(읽힘, 열, 한도=200) -> list:
    답 = []
    for _, ws, 제목 in 읽힘:
        if (j := 제목.자리.get(열)) is not None:
            답 += [줄[j] for 줄, _ in zip(자료줄(ws, 제목), range(30)) if j < len(줄) and not 빈값(줄[j])]
        if len(답) >= 한도:
            break
    return 답


def 닮음(값들: list, 다른값들: list) -> float:
    """0~1. 같은 값이 나오는 비율과, 글자를 종류로만 바꾼 모양(BL-1003 → A-9)이 겹치는 비율 가운데 큰 쪽"""
    if not 값들 or not 다른값들:
        return 0
    def 모양(v):
        return re.sub(r"[A-Za-z]+", "A", re.sub(r"[0-9]+", "9", re.sub(r"[가-힣]", "가", 정리(v))))
    왼, 오른 = Counter(map(모양, 값들)), Counter(map(모양, 다른값들))
    있는것 = {정리(v).casefold() for v in 다른값들}
    return max(sum(min(n / len(값들), 오른[k] / len(다른값들)) for k, n in 왼.items()),
               sum(정리(v).casefold() in 있는것 for v in 값들) / len(값들))


def 짧은보기(값들) -> list:
    return list(dict.fromkeys(보기(v)[:24] for v in 값들))[:3]


def 표본값(읽힘, 열) -> list:
    return 짧은보기(칸값들(읽힘, 열, 10))


def 칸묻기(글자, 열, 곳들, 추천, 확인) -> dict:
    파일, ws, 제목, 자리 = 곳들[0]
    값들 = [줄[자리] for 줄, _ in zip(자료줄(ws, 제목), range(20)) if 자리 < len(줄) and not 빈값(줄[자리])]
    return {"키": f"열:{글자}", "열": " ".join(열.split()), "추천": 추천, "확인": 확인, "값": 짧은보기(값들),
            "파일": 파일, "파일수": len({이름 for 이름, *_ in 곳들})}


def 견줄글(v, 종류) -> str:
    """중복 검사와 같은 방법으로 값을 견준다. 표기만 다른 날짜는 같은 값이다."""
    try:
        v = None if 빈값(v) else m.값바꾸기(v, 종류)
    except ValueError:
        pass
    return "" if 빈값(v) else 정리(v).casefold()


# ── 서버 ───────────────────────────────────────────────────

def 처리기(서버: 화면서버, 포트: int):
    화면글 = (여기 / "화면.html").read_text(encoding="utf-8")
    할일들 = {"home": 서버.홈, "sample": 서버.예시넣기, "next": 서버.진행, "result": 서버.결과보기, "open": 서버.엑셀열기,
            "rules": 서버.규칙보기, "save-rules": 서버.규칙저장, "discard": 서버.버리기}

    class 요청처리(BaseHTTPRequestHandler):
        def 답하기(self, 코드, 내용, 종류="application/json; charset=utf-8"):
            글 = 내용.encode() if isinstance(내용, str) else json.dumps(내용, ensure_ascii=False).encode()
            self.send_response(코드)
            for 이름, 값 in (("Content-Type", 종류), ("Content-Length", str(len(글))), ("Cache-Control", "no-store"),
                           ("X-Content-Type-Options", "nosniff"), ("X-Frame-Options", "DENY"), ("Referrer-Policy", "no-referrer"),
                           ("Content-Security-Policy", "default-src 'none'; style-src 'unsafe-inline'; script-src 'unsafe-inline'; connect-src 'self'")):
                self.send_header(이름, 값)
            self.end_headers()
            self.wfile.write(글)

        def 내컴퓨터인가(self) -> bool:
            return self.headers.get("Host") in (f"127.0.0.1:{포트}", f"localhost:{포트}")

        def do_GET(self):
            if not self.내컴퓨터인가():
                return self.답하기(403, {})
            if self.path == "/":
                return self.답하기(200, 화면글.replace("{{확인값}}", 서버.표), "text/html; charset=utf-8")
            if self.path == "/ping":
                return self.답하기(200, {"app": 신원(서버.바탕)})
            self.답하기(404, {})

        def do_POST(self):
            self.close_connection = True
            주소 = urlsplit(self.path)
            try:
                길이 = int(self.headers.get("Content-Length") or 0)
            except ValueError:
                길이 = -1
            if not self.내컴퓨터인가() or not secrets.compare_digest(self.headers.get("X-Token") or "", 서버.표):
                return self.답하기(403, {"오류": "화면을 새로 고친 뒤 다시 해 주세요."})
            if not 0 <= 길이 <= 최대크기:
                return self.답하기(413, {"오류": "50MB보다 큰 파일은 넣을 수 없습니다."})
            내용 = self.rfile.read(길이)
            try:
                with 서버.잠금:
                    if 주소.path == "/upload":
                        물음 = parse_qs(주소.query)
                        답 = 서버.올리기(물음.get("stage", [""])[0], 물음.get("name", [""])[0], 내용)
                    elif 할일 := 할일들.get(주소.path.removeprefix("/api/")):
                        답 = 할일(json.loads(내용 or b"{}"))
                    else:
                        return self.답하기(404, {})
                self.답하기(200, 답)
            except 안내오류 as e:
                self.답하기(400, {"오류": str(e)})
            except Exception as e:
                print(f"오류: {type(e).__name__}: {e}", file=sys.stderr, flush=True)
                self.답하기(500, {"오류": "예상하지 못한 문제가 생겼습니다. 받은 파일과 앞의 결과는 그대로 있습니다. 한 번 더 눌러 보고, 그래도 안 되면 처음 화면에서 파일을 다시 놓아 주세요."})

        def log_message(self, *_):
            pass
    return 요청처리


def 신원(바탕: Path) -> str:
    return "excel-merge-" + hashlib.sha256(str(바탕).encode()).hexdigest()[:12]


def 이미켜짐(포트, 바탕) -> bool:
    try:
        with urllib.request.urlopen(f"http://127.0.0.1:{포트}/ping", timeout=1) as r:
            return json.loads(r.read()).get("app") == 신원(바탕)
    except (OSError, ValueError, AttributeError):
        return False


def 켜기(바탕: Path = 여기 / "내작업", 브라우저=webbrowser.open) -> int:
    for 포트 in 포트들:
        if 이미켜짐(포트, 바탕):
            브라우저(f"http://127.0.0.1:{포트}/")
            print("이미 켜져 있어 그 화면을 열었습니다.")
            return 0
    for 포트 in 포트들:
        try:
            열린것 = ThreadingHTTPServer(("127.0.0.1", 포트), BaseHTTPRequestHandler)
            break
        except OSError:
            continue
    else:
        print("화면을 열지 못했습니다. 컴퓨터를 다시 켠 뒤 한 번 더 해 주세요.")
        return 1
    열린것.RequestHandlerClass = 처리기(화면서버(바탕), 포트)
    print(f"브라우저에서 화면이 열립니다. 열리지 않으면 http://127.0.0.1:{포트} 를 주소창에 적어 주세요.\n이 창을 닫으면 끝납니다.", flush=True)
    브라우저(f"http://127.0.0.1:{포트}/")
    try:
        열린것.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        열린것.server_close()
    return 0


if __name__ == "__main__":
    sys.exit(켜기())
