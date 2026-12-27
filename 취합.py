"""같은 양식의 엑셀 파일을 한 표로 합치고, 확인할 행과 수정 요청문을 따로 만든다.

    python 취합.py 초안 양식.xlsx 작업폴더    규칙.xlsx 초안을 만든다
    python 취합.py 실행 작업폴더              받은파일 폴더의 엑셀을 취합한다
    python 취합.py 점검 작업폴더              시트와 열을 미리 점검한다
    python 취합.py 반영 작업폴더              점검표에서 승인한 열 이름을 규칙에 추가한다
    python 취합.py                            작업 폴더를 번호로 골라 취합하거나 새 소재를 추가한다

읽는 순서: 규칙읽기 → 파일읽기 → 검사하기 → 저장하기. 자세한 동작은 docs/spec-엑셀취합.md에 있다.
"""
import datetime as dt
import json
import os
import re
import shlex
import subprocess
import sys
import tempfile
import unicodedata
from collections import Counter, defaultdict
from dataclasses import astuple, dataclass, field
from difflib import SequenceMatcher
from fnmatch import fnmatchcase
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

합계말 = {"합계", "총합계", "총계", "소계", "계"}
없음말 = {"없음", "내역없음", "집행내역없음", "해당없음", "해당사항없음", "해당내역없음"}
종류들 = ("글자", "숫자", "날짜")
제목줄_찾을_범위 = 20
제목줄없음 = "규칙의 열 이름이 절반 넘게 맞는 제목 줄이 없습니다. 다른 소재의 파일인지 확인해 주세요"


class 값문제(ValueError):
    """값을 읽지 못한 이유를 따로 알려 줄 때 쓴다."""


class 안내오류(Exception):
    """사용자가 고칠 수 있는 문제. 오류 코드 대신 안내문만 보여준다."""


# ── 자료 모양 ──────────────────────────────────────────────

@dataclass
class 열규칙:
    이름: str
    종류: str
    필수: bool


@dataclass
class 규칙:
    열: list
    별칭: dict                                   # 정리한 이름 → 열 이름
    계산: list = field(default_factory=list)     # (왼쪽 열, 기호, 오른쪽 열이나 숫자, 결과 열)
    중복: list = field(default_factory=list)     # [열 이름, ...]의 목록
    제출처: dict = field(default_factory=dict)   # 제출처 → 담당자
    연락: dict = field(default_factory=dict)     # 제출처 → (이메일, 마감일). 미제출 알림에만 쓴다
    시트포함: list = field(default_factory=list)
    시트제외: list = field(default_factory=list)
    시트줄: list = field(default_factory=list)   # (행 번호, 적은 이름). 맞는 시트가 없을 때 알리는 데 쓴다
    비교열: list = field(default_factory=list)


@dataclass
class 행:
    번호: int
    원본: dict                                   # 열 이름 → 적힌 값 그대로
    기타: str = ""                               # 규칙에 없는 열의 값
    칸문제: dict = field(default_factory=dict)   # 열 이름 → (종류, 이유). 값을 믿을 수 없는 칸
    값: dict = field(default_factory=dict)       # 형식을 맞춘 값
    문제: list = field(default_factory=list)     # (종류, 이유)
    시트: str = ""
    시트문제: list = field(default_factory=list) # 시트가 여럿일 때 이 행이 든 시트 전체의 문제
    문제대상: dict = field(default_factory=dict)  # (종류, 대상) → 이유

    def 문제추가(self, 종류, 대상, 이유):
        self.문제.append((종류, 이유))
        self.문제대상[종류, 대상] = 이유


@dataclass
class 시트결과:
    이름: str
    행들: list = field(default_factory=list)
    뺀행: list = field(default_factory=list)
    없음행: list = field(default_factory=list)   # "집행내역 없음"처럼 낼 자료가 없다고 적은 행
    건너뜀: str = ""                             # 합치지 못한 이유
    문제: list = field(default_factory=list)     # 시트 전체의 문제
    알림: list = field(default_factory=list)


@dataclass
class 파일결과:
    이름: str
    행들: list = field(default_factory=list)
    읽은행: int = 0
    뺀행: list = field(default_factory=list)     # (시트, 번호)
    없음행: list = field(default_factory=list)   # (시트, 번호)
    건너뜀: str = ""                             # 읽지 못한 이유
    문제: list = field(default_factory=list)     # 파일 전체의 문제
    시트문제: list = field(default_factory=list) # 일부 시트의 문제. 다른 시트의 행은 통과시킨다
    여러시트: bool = False                       # 자료가 있는 시트가 둘 이상
    알림: list = field(default_factory=list)     # 취합에는 지장 없는 내용
    제출처: str = ""
    비교못함: bool = False
    제외: bool = False
    못읽은시트: set = field(default_factory=set)
    읽은시트: set = field(default_factory=set)
    다른시트: set = field(default_factory=set)
    모든시트: list = field(default_factory=list)


@dataclass
class 제목분석:
    번호: int
    자리: dict
    모르는열: dict
    문제: list
    알림: list
    건너뜀: str = ""


# ── 작은 도구 ──────────────────────────────────────────────

def 정리(v) -> str:
    """비교용 글자. 띄어쓰기를 없애고, 맥과 윈도우가 다르게 저장하는 한글을 하나로 맞춘다."""
    return re.sub(r"\s+", "", unicodedata.normalize("NFC", "" if v is None else str(v)))


def 빈값(v) -> bool:
    return v is None or (isinstance(v, str) and not v.strip())


def 조사(말: str, 받침있음: str, 받침없음: str) -> str:
    끝 = ord(말[-1]) if 말 else 0
    return 말 + (받침있음 if 0xAC00 <= 끝 <= 0xD7A3 and (끝 - 0xAC00) % 28 else 받침없음)


def 위치(줄, 여러시트: bool) -> str:
    return f"'{줄.시트}' 시트 {줄.번호}행" if 여러시트 else f"{줄.번호}행"


def 쉼표나누기(v) -> list:
    return [s.strip() for s in str(v or "").split(",") if s.strip()]


# ── 규칙 읽기 ──────────────────────────────────────────────

def 규칙읽기(경로: Path) -> 규칙:
    if not 경로.exists():
        raise 안내오류(f"{경로}가 없습니다. 먼저 '초안' 명령으로 규칙 파일을 만들어 주세요.")
    try:
        wb = load_workbook(경로, data_only=True)
    except Exception:
        raise 안내오류(f"{경로}를 열 수 없습니다. 파일이 깨졌거나 암호가 걸려 있습니다.")

    def 줄들(시트, 칸수):
        if 시트 in wb.sheetnames:
            for n, 줄 in enumerate(wb[시트].iter_rows(min_row=2, max_col=칸수, values_only=True), 2):
                if not all(빈값(v) for v in 줄):
                    yield n, [v.strip() if isinstance(v, str) else v for v in 줄]

    잘못, 열, 별칭 = [], [], {}
    for n, (이름, 다른이름, 종류, 필수) in 줄들("열", 4):
        if 빈값(이름):
            잘못.append(f"'열' 시트 A{n}: 열 이름이 비어 있습니다.")
            continue
        이름 = str(이름)
        if 종류 not in 종류들:
            잘못.append(f"'열' 시트 C{n}: 종류는 글자, 숫자, 날짜 중 하나여야 합니다.")
        if not (빈값(필수) or 필수 == "예"):
            잘못.append(f"'열' 시트 D{n}: 필수는 '예'로 적거나 비워 주세요.")
        for 별 in [이름, *쉼표나누기(다른이름)]:
            if 별칭.get(정리(별), 이름) != 이름 or (별 == 이름 and any(c.이름 == 이름 for c in 열)):
                잘못.append(f"'열' 시트 {n}행: '{별}'이 두 번 나옵니다.")
            별칭[정리(별)] = 이름
        열.append(열규칙(이름, 종류, 필수 == "예"))
    if not 열 and not 잘못:
        잘못.append("'열' 시트에 열 이름을 하나 이상 적어 주세요.")

    종류표 = {c.이름: c.종류 for c in 열}
    계산 = []
    for n, (왼, 기호, 오른, 결과) in 줄들("계산", 4):
        기호 = {"x": "×", "X": "×", "*": "×"}.get(기호, 기호)
        if 기호 not in ("×", "+"):
            잘못.append(f"'계산' 시트 B{n}: 기호는 × 또는 +여야 합니다.")
        for 칸, v in (("A", 왼), ("C", 오른), ("D", 결과)):
            if 칸 == "C" and isinstance(v, (int, float)):
                continue
            if 종류표.get(v) != "숫자":
                잘못.append(f"'계산' 시트 {칸}{n}: '{v or ''}'은(는) '열' 시트에 있는 숫자 열이 아닙니다.")
        계산.append((왼, 기호, 오른, 결과))
    중복 = []
    for n, (칸들,) in 줄들("중복", 1):
        이름들 = 쉼표나누기(칸들)
        잘못 += [f"'중복' 시트 A{n}: '{v}'은(는) '열' 시트에 없는 이름입니다." for v in 이름들 if v not in 종류표]
        중복.append(이름들)
    제출처, 연락 = {}, {}
    for n, (곳, 담당, 이메일, 마감) in 줄들("제출처", 4):
        if 빈값(곳) or 정리(곳) in map(정리, 제출처):
            잘못.append(f"'제출처' 시트 A{n}: 제출처가 비었거나 두 번 나옵니다.")
        제출처[str(곳)] = str(담당 or "")
        if not 빈값(이메일) and not re.fullmatch(r"[^@\s]+@[^@\s]+", str(이메일)):
            잘못.append(f"'제출처' 시트 C{n}: 이메일 주소가 아닙니다.")
        try:
            연락[str(곳)] = (str(이메일 or ""), None if 빈값(마감) else 값바꾸기(마감, "날짜"))
        except ValueError:
            잘못.append(f"'제출처' 시트 D{n}: 마감일을 날짜로 읽을 수 없습니다.")
    시트선택, 시트줄 = {"포함": [], "제외": []}, []
    for n, (동작, 이름) in 줄들("시트 선택", 2):
        if 동작 not in 시트선택 or 빈값(이름):
            잘못.append(f"'시트 선택' 시트 {n}행: A열에 포함 또는 제외, B열에 시트 이름이나 패턴을 적어 주세요.")
        else:
            시트선택[동작].append(시트글자(이름))
            시트줄.append((n, str(이름).strip()))
    비교열 = []
    for n, (이름,) in 줄들("재제출 비교", 1):
        이름 = str(이름)
        if 이름 not in 종류표 or 이름 in 비교열:
            잘못.append(f"'재제출 비교' 시트 A{n}: '열' 시트에 있는 열 이름을 한 번씩 적어 주세요({이름}).")
        비교열.append(이름)
    wb.close()
    if 잘못:
        raise 안내오류("규칙 파일에서 고칠 곳이 있어 취합을 시작하지 않았습니다.\n- " + "\n- ".join(잘못))
    return 규칙(열, 별칭, 계산, 중복, 제출처, 연락, 시트선택["포함"], 시트선택["제외"], 시트줄, 비교열)


# ── 파일 읽기 ──────────────────────────────────────────────

def 초안만들기(양식: Path, 폴더: Path):
    규칙경로 = 폴더 / "규칙.xlsx"
    if 규칙경로.exists():
        raise 안내오류(f"{규칙경로}가 이미 있어 덮어쓰지 않았습니다. 새로 만들려면 먼저 다른 곳으로 옮겨 주세요.")
    초안저장(양식제목(양식), 폴더)


def 양식제목(양식: Path):
    """(기준 시트, 줄 번호, 열 이름들, [(다른 이름, 시트들)])을 돌려준다. 같은 뜻인지는 짐작하지 않는다."""
    try:
        시트들 = load_workbook(양식, data_only=True).worksheets
    except Exception:
        raise 안내오류(f"{양식}을(를) 열 수 없습니다. 암호가 없는 .xlsx 파일이 맞는지 확인해 주세요.")
    후보 = []
    for ws in 시트들:
        for n, 줄 in enumerate(ws.iter_rows(max_row=제목줄_찾을_범위, values_only=True), 1):
            이름들 = list(dict.fromkeys(" ".join(str(v).split()) for v in 줄 if not 빈값(v)))
            if len(이름들) >= 2:
                후보.append((ws.title, n, 이름들))
                break
    if not 후보:
        raise 안내오류(f"{양식.name}의 시트({', '.join(ws.title for ws in 시트들)}) 앞 {제목줄_찾을_범위}줄에서 제목 줄을 찾지 못했습니다. "
                   "열 이름이 두 칸 이상 적힌 줄이 있어야 합니다.")
    기준, 줄번호, 이름들 = max(후보, key=lambda x: len(x[2]))   # 같으면 앞의 시트
    있는것, 다른 = {정리(v) for v in 이름들}, {}
    for 시트, _, 것들 in 후보:
        for v in 것들:
            if 정리(v) not in 있는것:
                다른.setdefault(정리(v), (v, []))[1].append(시트)
    return 기준, 줄번호, 이름들, list(다른.values())


def 초안저장(제목, 폴더: Path):
    기준, 줄번호, 이름들, 다른이름 = 제목
    규칙경로 = 폴더 / "규칙.xlsx"
    wb = Workbook()
    wb.active.title = "열"
    for 시트, 제목, 줄들 in (
        ("열", ["열 이름", "같은 뜻의 이름", "종류", "필수"], [[v, None, "글자", None] for v in 이름들]),
        ("계산", ["왼쪽 열", "기호", "오른쪽", "결과 열"], []),
        ("중복", ["함께 비교할 열"], []),
        ("제출처", ["제출처", "담당자", "이메일", "마감일"], []),
        ("시트 선택", ["동작", "시트 이름 또는 패턴"], []),
        ("재제출 비교", ["행을 식별할 열"], []),
        *([("다른 이름", ["다른 시트에서 찾은 이름", "시트"], [[v, ", ".join(곳들)] for v, 곳들 in 다른이름])] if 다른이름 else []),
    ):
        시트쓰기(wb[시트] if 시트 in wb.sheetnames else wb.create_sheet(시트), 제목, 줄들)
        for j in range(1, len(제목) + 1):
            wb[시트].column_dimensions[get_column_letter(j)].width = 24
    for 시트, 범위, 고를것 in (("열", "C2:C200", "글자,숫자,날짜"), ("열", "D2:D200", "예"), ("계산", "B2:B200", "×,+"),
                         ("시트 선택", "A2:A200", "포함,제외")):
        목록 = DataValidation(type="list", formula1=f'"{고를것}"', allow_blank=True)
        목록.add(범위)
        wb[시트].add_data_validation(목록)
    (폴더 / "받은파일").mkdir(parents=True, exist_ok=True)
    wb.save(규칙경로)
    print(f"'{기준}' 시트의 {줄번호}번째 줄을 제목 줄로 읽었습니다: {', '.join(이름들)}")
    if 다른이름:
        print(f"다른 시트에서 찾은 이름 {len(다른이름)}개를 '다른 이름' 시트에 적었습니다. 뜻이 같으면 '열' 시트의 '같은 뜻의 이름'에 옮겨 주세요.")
    print(f"{규칙경로}를 만들었습니다. 열어서 종류와 필수 항목을 고친 뒤, 취합할 파일을 {폴더 / '받은파일'}에 넣어 주세요.")


def 시트글자(이름) -> str:
    """열 이름을 맞출 때처럼 띄어쓰기를 무시하고, 영문 대소문자도 구분하지 않는다."""
    return 정리(이름).casefold()


def 시트선택(이름, 규: 규칙) -> bool:
    이름 = 시트글자(이름)
    return (not 규.시트포함 or any(fnmatchcase(이름, p) for p in 규.시트포함)) and not any(
        fnmatchcase(이름, p) for p in 규.시트제외)


def 안맞는시트(시트이름들, 규: 규칙) -> list:
    """'시트 선택'에서 어느 시트에도 맞지 않는 줄. 이름을 잘못 적으면 빼려던 시트가 합쳐지므로 알린다."""
    이름들 = {시트글자(이름) for 이름 in 시트이름들}
    if not 이름들:   # 열린 파일이 없으면 판단할 수 없다
        return []
    return [(n, f"'시트 선택' {n}행의 '{적은것}'에 맞는 시트가 받은 파일에 없습니다. 시트 이름을 확인해 주세요.")
            for n, 적은것 in 규.시트줄 if not any(fnmatchcase(이름, 시트글자(적은것)) for 이름 in 이름들)]


def 파일열기(경로):
    if 경로.suffix.lower() != ".xlsx":
        raise 안내오류(".xlsx 파일이 아닙니다")
    try:
        return load_workbook(경로, data_only=True), load_workbook(경로)
    except Exception:
        raise 안내오류("파일이 깨졌거나 암호가 걸려 있어 열 수 없습니다")


def 시트비었음(ws):
    return all(빈값(v) for 줄 in ws.iter_rows(values_only=True) for v in 줄)


def 파일읽기(경로: Path, 규: 규칙) -> 파일결과:
    결과 = 파일결과(unicodedata.normalize("NFC", 경로.name))
    try:
        값책, 식책 = 파일열기(경로)
    except 안내오류 as e:
        결과.건너뜀 = str(e)
        return 결과
    결과.모든시트 = [ws.title for ws in 식책.worksheets]
    대상 = [ws for ws in 식책.worksheets if 시트선택(ws.title, 규)]
    뺀시트 = [ws.title for ws in 식책.worksheets if ws not in 대상]
    if 뺀시트:
        결과.알림.append(f"시트 선택 규칙으로 제외: {', '.join(뺀시트)}")
    if 뺀시트 and not 대상:
        결과.제외 = True
    쌍들 = [(값책[ws.title], ws) for ws in 대상 if not 시트비었음(ws)]

    합칠것, 못합침, 딴시트 = [], [], []
    for 값시트, 식시트 in 쌍들:
        시트 = 시트읽기(값시트, 식시트, 규)
        if 시트 is None:
            if 규.시트포함:
                못합침.append(시트결과(식시트.title, 건너뜀=제목줄없음))
            else:
                딴시트.append(식시트.title)
        else:
            (못합침 if 시트.건너뜀 else 합칠것).append(시트)
            if 식시트.sheet_state != "visible" and not 시트.건너뜀:
                결과.알림.append(f"숨긴 시트도 읽었습니다: {시트.이름}")
    값책.close()
    식책.close()
    결과.읽은시트 = {t.이름 for t in 합칠것}
    결과.못읽은시트 = {t.이름 for t in 못합침}
    결과.다른시트 = set(딴시트)
    if 결과.제외:
        return 결과
    if not 합칠것:
        if len(쌍들) == 1 and 못합침:
            결과.건너뜀 = 못합침[0].건너뜀
        else:
            결과.건너뜀 = " / ".join(f"'{t.이름}' 시트: {t.건너뜀}" for t in 못합침) or 제목줄없음
        return 결과

    자료 = [t for t in 합칠것 if t.행들]
    결과.여러시트 = len(자료) > 1
    if not 자료:
        결과.문제 = list(dict.fromkeys(s for t in 합칠것 for s in t.문제))
        if not any(t.없음행 for t in 합칠것):
            결과.문제.append("제목 줄 아래에 자료가 없습니다")
    for t in 합칠것:
        결과.없음행 += [(t.이름, n) for n in t.없음행]
        결과.뺀행 += [(t.이름, n) for n in t.뺀행]
        if not t.행들:
            if 자료:
                결과.알림.append(f"자료가 없는 시트: {t.이름}")
            continue
        결과.행들 += t.행들
        if 결과.여러시트:
            결과.시트문제 += [f"'{t.이름}' 시트: {s}" for s in t.문제]
            결과.알림 += [f"'{t.이름}' 시트: {s}" for s in t.알림]
            for 줄 in t.행들:
                줄.시트문제 = t.문제
        else:
            결과.문제 += t.문제
            결과.알림 += t.알림
    결과.읽은행 = len(결과.행들)
    결과.시트문제 += [f"'{t.이름}' 시트를 합치지 못했습니다: {t.건너뜀}" for t in 못합침]
    if 못합침:
        결과.비교못함 = True
    if 결과.여러시트:
        결과.알림.insert(0, "합친 시트: " + ", ".join(f"{t.이름} {len(t.행들)}행" for t in 자료))
    if 딴시트:
        결과.알림.append(f"규칙의 열 이름이 없어 읽지 않은 시트: {', '.join(딴시트)}")
    return 결과


def 시트제목(값시트, 규: 규칙):
    """취합과 점검이 같은 제목 줄과 열 배치를 쓴다."""
    # 규칙의 열 이름이 가장 많이 나오는 줄을 제목 줄로 본다
    제목번호, 맞은수 = 0, 0
    for n, 줄 in enumerate(값시트.iter_rows(max_row=제목줄_찾을_범위, values_only=True), 1):
        수 = len({규.별칭[정리(v)] for v in 줄 if 정리(v) in 규.별칭})
        if 수 > 맞은수:
            제목번호, 맞은수 = n, 수
    if not 맞은수:
        return None
    문제, 알림 = [], []
    자리, 모름 = {}, {}   # 열 이름 → 칸 위치, 칸 위치 → 규칙에 없는 제목
    for j, v in enumerate(next(값시트.iter_rows(min_row=제목번호, max_row=제목번호, values_only=True))):
        이름 = 규.별칭.get(정리(v))
        if 이름 and 이름 not in 자리:
            자리[이름] = j
        elif 이름:
            모름[j] = str(v).strip()
            문제.append(f"'{이름}'에 해당하는 열이 두 번 나옵니다")
        elif not 빈값(v):
            모름[j] = str(v).strip()
            문제.append(f"'{모름[j]}'은(는) 규칙에 없는 열입니다")
    for c in 규.열:
        if c.이름 not in 자리:
            (문제 if c.필수 else 알림).append(f"{'필수 ' if c.필수 else ''}열이 없습니다: {c.이름}")
    제목병합 = sorted(str(m) for m in 값시트.merged_cells.ranges if m.min_row <= 제목번호 <= m.max_row)
    건너뜀 = ""
    if 맞은수 * 2 <= len(규.열):
        건너뜀 = 제목줄없음
    elif 제목병합:
        건너뜀 = f"제목 줄에 병합된 칸이 있습니다({', '.join(제목병합[:5])})"
    return 제목분석(제목번호, 자리, 모름, 문제, 알림, 건너뜀)


def 시트읽기(값시트, 식시트, 규: 규칙):
    제목 = 시트제목(값시트, 규)
    if 제목 is None:
        return None
    결과 = 시트결과(식시트.title, 건너뜀=제목.건너뜀, 문제=제목.문제, 알림=제목.알림)
    if 결과.건너뜀:
        return 결과
    제목번호, 자리, 모름 = 제목.번호, 제목.자리, 제목.모르는열
    병합들 = [m for m in 값시트.merged_cells.ranges if m.max_row >= 제목번호]

    채움, 병합칸, 병합행 = 병합나누기(병합들, 값시트, 식시트, 자리, 규, 결과)
    필수 = [c.이름 for c in 규.열 if c.필수]
    셀열 = [c.이름 for c in 규.열 if c.종류 != "글자" and c.이름 in 자리]
    제목없는열 = set()
    for 값줄, 식줄 in zip(값시트.iter_rows(min_row=제목번호 + 1), 식시트.iter_rows(min_row=제목번호 + 1)):
        if all(빈값(c.value) for c in 식줄):
            continue
        번호 = 식줄[0].row
        값들 = [c.value for c in 값줄]
        원본 = {이름: 값들[j] for 이름, j in 자리.items()}
        if any(정리(v).rstrip(":：") in 합계말 for v in 값들) and any(빈값(원본.get(이름)) for 이름 in 필수):
            결과.뺀행.append(번호)
            continue
        # 금액이나 날짜가 적힌 행은 "없음"이라는 말이 있어도 빼지 않는다
        if 셀열 and any(정리(v) in 없음말 for v in 값들) and all(
                빈값(식줄[자리[이름]].value) and (번호, 이름) not in 채움 and (번호, 이름) not in 병합칸
                or 정리(원본[이름]) in {"-", *없음말} for 이름 in 셀열):
            결과.없음행.append(번호)
            continue
        칸문제 = {}
        for 이름, j in 자리.items():
            줄번호 = 채움.get((번호, 이름), 번호)
            값칸, 식칸 = (값줄[j], 식줄[j]) if 줄번호 == 번호 else (값시트.cell(줄번호, j + 1), 식시트.cell(줄번호, j + 1))
            원본[이름] = 값칸.value
            if (번호, 이름) in 병합칸:
                칸문제[이름] = ("병합", f"{조사(이름, '이', '가')} {병합칸[번호, 이름]}에 병합되어 있어 행마다의 값을 알 수 없습니다")
            elif 식칸.data_type == "f" and 값칸.value is None:
                칸문제[이름] = ("수식", f"{이름}에 있는 수식의 계산 결과가 저장되어 있지 않습니다")
                원본[이름] = str(getattr(식칸.value, "text", 식칸.value))
            elif 값칸.data_type == "e":
                칸문제[이름] = ("수식", f"{이름}에 수식 오류({값칸.value})가 있습니다")
        기타 = []
        for j, v in enumerate(값들):
            if j not in 자리.values() and not 빈값(v):
                기타.append(f"{모름.get(j, get_column_letter(j + 1) + '열')}={v}")
                if j not in 모름:
                    제목없는열.add(get_column_letter(j + 1))
        줄 = 행(번호, 원본, "; ".join(기타), 칸문제, 시트=결과.이름)
        if 번호 in 병합행:
            줄.문제추가("병합", "", f"여러 열에 걸쳐 병합된 칸이 있습니다({', '.join(병합행[번호])})")
        결과.행들.append(줄)
    if 제목없는열:
        결과.문제.append(f"제목 없이 값만 있는 열이 있습니다: {', '.join(sorted(제목없는열))}")
    return 결과


def 병합나누기(병합들, 값시트, 식시트, 자리, 규: 규칙, 결과: 시트결과):
    """자료에 병합된 칸을 채울 것과 사람이 볼 것으로 나눈다. 채운 위치는 결과.알림에 적는다.

    채움: (행, 열 이름) → 값을 가져올 행 / 병합칸: (행, 열 이름) → 병합 위치 / 병합행: 행 → [병합 위치]
    """
    채움, 병합칸, 병합행, 채운곳 = {}, {}, defaultdict(list), defaultdict(list)
    종류 = {c.이름: c.종류 for c in 규.열}
    열이름 = {j + 1: 이름 for 이름, j in 자리.items()}
    for m in sorted(병합들, key=lambda m: (m.min_col, m.min_row)):
        이름들 = [열이름[j] for j in range(m.min_col, m.max_col + 1) if j in 열이름]
        줄들 = range(m.min_row, min(m.max_row, 식시트.max_row) + 1)
        if not 이름들:
            continue
        if m.min_col != m.max_col:
            for n in 줄들:
                병합행[n].append(str(m))
        elif not 빈값(식시트.cell(m.min_row, m.min_col).value):
            이름 = 이름들[0]
            if 종류[이름] == "숫자":   # 금액 하나를 줄마다 채우면 합계가 부푼다
                병합칸.update({(n, 이름): str(m) for n in 줄들})
            else:
                채움.update({(n, 이름): m.min_row for n in 줄들})
                채운곳[이름].append(str(m))
    if 채운곳:
        결과.알림.append("병합된 칸의 값을 채웠습니다: " + ", ".join(f"{이름} {'·'.join(곳)}" for 이름, 곳 in 채운곳.items()))
    return 채움, 병합칸, 병합행


def 받은파일목록(폴더: Path) -> list:
    if not 폴더.is_dir():
        raise 안내오류(f"{폴더} 폴더가 없습니다. 폴더를 만들고 취합할 파일을 넣어 주세요.")
    return sorted((f for f in 폴더.iterdir() if f.is_file() and not f.name.startswith((".", "~$")) and f.name != "Thumbs.db"),
                  key=lambda f: unicodedata.normalize("NFC", f.name))


def 제출처찾기(파일들: list, 규: 규칙):
    if not 규.제출처:
        return
    for f in 파일들:
        맞음 = [곳 for 곳 in 규.제출처 if 정리(곳) in 정리(f.이름)]
        맞음 = [a for a in 맞음 if not any(a != b and 정리(a) in 정리(b) for b in 맞음)]
        if len(맞음) == 1:
            f.제출처 = 맞음[0]
        else:
            f.문제.append("파일 이름에서 제출처를 찾지 못했습니다" if not 맞음
                        else f"파일 이름에 제출처가 여러 곳 나옵니다: {', '.join(맞음)}")
    수 = Counter(f.제출처 for f in 파일들 if f.제출처)
    for f in 파일들:
        if 수[f.제출처] > 1:
            f.문제.append(f"{f.제출처}에서 낸 파일이 {수[f.제출처]}개입니다. 어느 것을 쓸지 정해 주세요")


# ── 검사 ───────────────────────────────────────────────────

숫자꼴 = re.compile(r"[+-]?([0-9]+|[0-9]{1,3}(,[0-9]{3})+)(\.[0-9]+)?")
# 날짜 뒤의 요일과 시각. 띄어쓰기를 지우고 읽으면 "2026-11-2 14:31"이 21일 4:31도 되므로 사이가 나뉜 것만 받는다
날짜꼬리 = (r"(?:\s*\(\s*(?P<요일>[월화수목금토일])(?:요일)?\s*\))?"
         r"(?:(?:[\s,]+|(?<=[.일)]))(?P<시>[0-9]{1,2}):(?P<분>[0-9]{2})(?::(?P<초>[0-9]{2}))?)?")
날짜꼴들 = [re.compile(p.replace(" ", r"\s*") + 날짜꼬리) for p in (
    r"([0-9]{4}) - ([0-9]{1,2}) - ([0-9]{1,2})",
    r"([0-9]{4}) \. ([0-9]{1,2}) \. ([0-9]{1,2})(?: \.)?",
    r"([0-9]{4}) / ([0-9]{1,2}) / ([0-9]{1,2})",
    r"([0-9]{4}) 년 ([0-9]{1,2}) 월 ([0-9]{1,2}) 일",
    r"([0-9]{4})([0-9]{2})([0-9]{2})",
)]


def 값바꾸기(v, 종류: str):
    """뜻이 하나인 값만 형식을 맞춘다. 읽을 수 없으면 ValueError를 낸다."""
    if 종류 == "숫자":
        if isinstance(v, (int, float)) and not isinstance(v, bool):
            return v
        글 = v.strip() if isinstance(v, str) else ""
        if not 숫자꼴.fullmatch(글):
            raise ValueError
        글 = 글.replace(",", "")
        return float(글) if "." in 글 else int(글)
    if 종류 == "날짜":
        if isinstance(v, dt.datetime):
            return v.date() if v.time() == dt.time() else v
        if isinstance(v, dt.date):
            return v
        글 = unicodedata.normalize("NFC", str(v)).strip() if isinstance(v, (str, int)) else ""
        for 꼴 in 날짜꼴들:
            if m := 꼴.fullmatch(글):
                날 = dt.date(*map(int, m.group(1, 2, 3)))   # 없는 날짜나 시각이면 ValueError
                시각 = dt.time(int(m["시"] or 0), int(m["분"] or 0), int(m["초"] or 0))
                if m["요일"] and m["요일"] != "월화수목금토일"[날.weekday()]:
                    raise 값문제(f"요일이 날짜와 맞지 않습니다({날}은 {'월화수목금토일'[날.weekday()]}요일)")
                return dt.datetime.combine(날, 시각) if 시각 != dt.time() else 날
        raise ValueError
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return unicodedata.normalize("NFC", str(v)).strip()


def 행검사(줄: 행, 규: 규칙):
    for c in 규.열:
        적힌값 = 줄.원본.get(c.이름)
        if c.이름 in 줄.칸문제:
            종류, 이유 = 줄.칸문제[c.이름]
            줄.문제추가(종류, c.이름, 이유)
        elif 빈값(적힌값):
            if c.필수 and c.이름 in 줄.원본:   # 열 자체가 없으면 파일 문제로 이미 적었다
                줄.문제추가("빈칸", c.이름, f"{조사(c.이름, '이', '가')} 비어 있습니다")
        else:
            try:
                줄.값[c.이름] = 값바꾸기(적힌값, c.종류)
            except 값문제 as e:
                줄.문제추가(c.종류, c.이름, f"{c.이름}의 {e}: {적힌값}")
            except ValueError:
                줄.문제추가(c.종류, c.이름, f"{조사(c.이름, '을', '를')} {'숫자로' if c.종류 == '숫자' else '날짜로'} 읽을 수 없습니다: {적힌값}")
    for 왼, 기호, 오른, 결과 in 규.계산:
        a, b, 적힌 = 줄.값.get(왼), 오른 if isinstance(오른, (int, float)) else 줄.값.get(오른), 줄.값.get(결과)
        if None in (a, b, 적힌):
            continue
        맞는값 = a * b if 기호 == "×" else a + b
        if abs(맞는값 - 적힌) > 1e-6:
            줄.문제추가("계산", (왼, 기호, 오른, 결과), f"{왼} {기호} {오른} = {맞는값:,}인데 {결과}에 {적힌:,}(으)로 적혀 있습니다")


def 중복검사(파일들: list, 규: 규칙):
    for 칸들 in 규.중복:
        묶음 = defaultdict(list)
        for f in 파일들:
            for 줄 in f.행들:
                열쇠 = tuple(정리(줄.값.get(c)).casefold() for c in 칸들)
                if all(열쇠):
                    묶음[열쇠].append((f, 줄))
        for 같은것 in 묶음.values():
            for f, 줄 in 같은것 if len(같은것) > 1 else ():
                곳들 = [f"{'이 파일' if g is f else g.이름} {위치(다른, g.여러시트)}" for g, 다른 in 같은것 if 다른 is not 줄]
                더 = f" 외 {len(곳들) - 3}곳" if len(곳들) > 3 else ""
                줄.문제추가("중복", tuple(칸들), f"{', '.join(칸들)} 값이 {', '.join(곳들[:3])}{더}과 같습니다")


def 검사하기(파일들: list, 규: 규칙):
    비교열 = {c for 칸들 in 규.중복 for c in 칸들}
    for f in 파일들:
        for 줄 in f.행들:
            행검사(줄, 규)
        빠진시트 = list(dict.fromkeys(줄.시트 for 줄 in f.행들 if 비교열 - 줄.원본.keys()))
        f.비교못함 = bool(규.중복 and (f.건너뜀 or f.비교못함 or 빠진시트))
        if 규.중복 and 빠진시트 and f.여러시트:
            f.알림.append(f"중복 비교에서 빠진 시트: {', '.join(빠진시트)}")
        elif 규.중복 and (f.건너뜀 or 빠진시트):
            f.알림.append("이 파일은 중복 비교에서 빠졌습니다")
    중복검사(파일들, 규)


# ── 저장 ───────────────────────────────────────────────────

def 시트쓰기(ws, 제목, 줄들):
    ws.append(제목)
    for i, 줄 in enumerate(줄들, 2):
        for j, v in enumerate(줄, 1):
            if v is None:
                continue
            if isinstance(v, str):
                v = ILLEGAL_CHARACTERS_RE.sub("", v)
            칸 = ws.cell(i, j, v)
            if 칸.data_type in ("f", "e"):   # 받은 글자가 수식으로 실행되지 않게 한다
                칸.data_type = "s"
            elif isinstance(v, dt.date) and not isinstance(v, dt.datetime):
                칸.number_format = "yyyy-mm-dd"
    for j, 이름 in enumerate(제목, 1):
        ws.cell(1, j).font = Font(bold=True)
        ws.cell(1, j).fill = PatternFill("solid", fgColor="E7EEF7")
        ws.column_dimensions[get_column_letter(j)].width = 60 if 이름 == "이유" else 28 if "파일" in 이름 else 16
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions


def 엑셀교체(wb, 경로):
    """완성한 엑셀 파일로 한 번에 교체한다."""
    경로.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(dir=경로.parent) as 임시:
        저장경로 = Path(임시) / 경로.name
        wb.save(저장경로)
        try:
            저장경로.replace(경로)
        except PermissionError:
            raise 안내오류(f"{경로.name}을(를) 닫은 뒤 다시 실행해 주세요.")


점검열 = ["파일", "시트", "제목 행", "상태", "이유"]
매핑열 = ["미등록 열 이름", "추천 열", "승인할 열", "파일", "시트"]


def 열추천(이름, 제목, 규):
    이름 = 정리(이름).casefold()
    점수 = defaultdict(float)
    for 별, 열 in 규.별칭.items():
        if 열 not in 제목.자리:
            점수[열] = max(점수[열], SequenceMatcher(None, 이름, 별.casefold(), autojunk=False).ratio())
    if not 점수:
        return None
    최고 = max(점수.values())
    후보 = [열 for 열, 수 in 점수.items() if 최고 - 수 < 0.1]
    return 후보[0] if 최고 >= 0.5 and len(후보) == 1 else None


def 매핑읽기(경로: Path) -> list:
    """점검표의 '열 매핑' 줄들: 미등록 열 이름, 추천 열, 승인할 열, 파일, 시트"""
    try:
        점검책 = load_workbook(경로, read_only=True)
    except Exception:
        raise 안내오류(f"{경로.name}를 열 수 없습니다.")
    try:
        if "열 매핑" not in 점검책 or [c.value for c in 점검책["열 매핑"][1]] != 매핑열:
            raise 안내오류(f"{경로.name}에 '열 매핑' 시트 또는 제목 줄이 맞지 않습니다.")
        return list(점검책["열 매핑"].iter_rows(min_row=2, min_col=1, max_col=len(매핑열), values_only=True))
    finally:
        점검책.close()


def 점검(폴더: Path) -> Path:
    규, 경로들 = 입력읽기(폴더)
    점검경로 = 폴더 / "결과" / "점검결과.xlsx"
    승인 = {}   # (미등록 열 이름, 파일, 시트) → 담당자가 적은 열. 다시 점검해도 지우지 않는다
    if 점검경로.exists():
        try:
            승인 = {(별, 파일, 시트): 열 for 별, _, 열, 파일, 시트 in 매핑읽기(점검경로) if not 빈값(열)}
        except 안내오류 as e:
            raise 안내오류(f"{e} 적어 둔 승인이 지워지지 않도록 점검을 멈췄습니다. 파일을 닫거나 이름을 바꾼 뒤 다시 점검해 주세요.")
    현황, 매핑, 시트들 = [], [], []
    for 경로 in 경로들:
        파일명 = unicodedata.normalize("NFC", 경로.name)
        try:
            값책, 식책 = 파일열기(경로)
        except 안내오류 as e:
            현황.append([파일명, None, None, "읽지 못함", str(e)])
            continue
        for ws in 식책.worksheets:
            이름 = ws.title
            시트들.append(이름)
            if not 시트선택(이름, 규):
                현황.append([파일명, 이름, None, "제외", "시트 선택 규칙으로 제외했습니다"])
                continue
            if 시트비었음(ws):
                현황.append([파일명, 이름, None, "빈 시트", None])
                continue
            제목 = 시트제목(값책[이름], 규)
            if 제목 is None:
                상태 = "읽지 못함" if 규.시트포함 else "건너뜀"
                현황.append([파일명, 이름, None, 상태, 제목줄없음])
                continue
            상태 = "읽지 못함" if 제목.건너뜀 else "확인 필요" if 제목.문제 else "취합 가능"
            이유 = " / ".join([s for s in [제목.건너뜀, *제목.문제, *제목.알림] if s])
            현황.append([파일명, 이름, 제목.번호, 상태, 이유 or None])
            for 미등록 in dict.fromkeys(제목.모르는열.values()):
                if 정리(미등록) not in 규.별칭:
                    매핑.append([미등록, 열추천(미등록, 제목, 규), 승인.pop((미등록, 파일명, 이름), None), 파일명, 이름])
        값책.close()
        식책.close()
    안맞음 = 안맞는시트(시트들, 규)
    wb = Workbook()
    wb.active.title = "시트 점검"
    시트쓰기(wb.active, 점검열, 현황 + [["규칙.xlsx", "시트 선택", None, "확인 필요", 안내] for _, 안내 in 안맞음])
    시트쓰기(wb.create_sheet("열 매핑"), 매핑열, 매핑)
    엑셀교체(wb, 점검경로)
    print(f"사전 점검을 마쳤습니다. 시트·파일 {len(현황)}건, 미등록 열 {len(매핑)}건")
    for _, 안내 in 안맞음:
        print(f"주의: {안내}")
    if 빠짐 := sum(규.별칭.get(정리(별)) != str(열).strip() for (별, _, _), 열 in 승인.items()):
        print(f"주의: 반영하지 않은 승인 {빠짐}개는 그 열이나 파일이 없어져 새 점검표에 옮기지 않았습니다.")
    print(f"결과: {점검경로}")
    return 점검경로


def 매핑반영(폴더: Path) -> int:
    규칙경로 = 폴더 / "규칙.xlsx"
    규 = 규칙읽기(규칙경로)
    점검경로 = 폴더 / "결과" / "점검결과.xlsx"
    if not 점검경로.exists():
        raise 안내오류("점검결과.xlsx가 없습니다. 먼저 사전 점검을 실행해 주세요.")
    승인행들 = 매핑읽기(점검경로)

    추가, 잘못, 별칭 = defaultdict(list), [], dict(규.별칭)
    이름들 = {c.이름 for c in 규.열}
    for n, (별, _, 이름, *_) in enumerate(승인행들, 2):
        if 빈값(이름):
            continue
        이름 = str(이름).strip()
        별 = str(별).strip() if 별 is not None else ""
        if not 별 or "," in 별 or 이름 not in 이름들:
            잘못.append(f"'열 매핑' {n}행: 미등록 열 이름과 '열' 시트의 정확한 열 이름을 적어 주세요. 별칭에 쉼표는 쓸 수 없습니다.")
        elif 정리(별) in 별칭:
            if 별칭[정리(별)] != 이름:
                잘못.append(f"'열 매핑' {n}행: '{별}'은(는) 이미 '{별칭[정리(별)]}'에 연결되어 있습니다.")
        else:
            별칭[정리(별)] = 이름
            추가[이름].append(별)
    if 잘못:
        raise 안내오류("승인할 열을 확인해 주세요.\n- " + "\n- ".join(잘못))
    if 추가:
        wb = load_workbook(규칙경로)
        for 이름칸, 별칭칸 in wb["열"].iter_rows(min_row=2, max_col=2):
            이름 = str(이름칸.value).strip()
            if 이름 in 추가:
                별칭칸.value = ", ".join([*쉼표나누기(별칭칸.value), *추가[이름]])
                별칭칸.data_type = "s"
        엑셀교체(wb, 규칙경로)
        wb.close()
    수 = sum(map(len, 추가.values()))
    print(f"규칙.xlsx에 새 열 이름 {수}개를 반영했습니다.")
    return 수


비교기록이름 = "재제출기록.json"


def 비교기록(파일들, 규):
    설정 = [규.비교열, [astuple(c) for c in 규.열], 규.계산, 규.중복,
          sorted(규.제출처), 규.시트포함, 규.시트제외]
    파일표 = {}
    for f in 파일들:
        if f.이름 in 파일표:
            파일표[f.이름] = {"읽지못함": "이름이 같은 파일이 두 개 이상 있습니다", "행": [],
                            "누락": [], "읽은시트": [], "다른시트": []}
            continue
        행들 = []
        for 줄 in f.행들:
            식별값 = [줄.값.get(c) for c in 규.비교열]
            값 = {c: 줄.값.get(c, 원본) for c, 원본 in 줄.원본.items()}
            문제 = [("파일", s, s) for s in f.문제] + [("시트", s, s) for s in 줄.시트문제]
            문제 += [(종류, 대상, 이유) for (종류, 대상), 이유 in 줄.문제대상.items()]
            행들.append({"식별값": 식별값, "시트": 줄.시트, "번호": 줄.번호, "값": 값, "문제": 문제})
        파일표[f.이름] = {"읽지못함": f.건너뜀 or ("선택된 시트가 없습니다" if f.제외 else ""),
                       "행": 행들, "누락": sorted(f.못읽은시트),
                       "읽은시트": sorted(f.읽은시트), "다른시트": sorted(f.다른시트)}
    # 이번 결과와 저장된 결과는 같은 자료형으로 비교한다. 날짜와 시각은 문자열로 남긴다.
    return json.dumps({"설정": 설정, "별칭": 규.별칭, "파일": 파일표}, ensure_ascii=False, default=str)


def 지난결과(바탕):
    if not 바탕.is_dir():
        return None
    후보 = []
    for p in 바탕.iterdir():
        m = re.fullmatch(r"(\d{4}-\d{2}-\d{2}_\d{6})(?:_(\d+))?", p.name)
        if m and (p / "취합결과.xlsx").is_file():
            후보.append((m[1], int(m[2] or 1), p))
    return max(후보)[2] if 후보 else None


def 식별값묶기(파일, 이번, 파일명, 결과):
    묶음 = defaultdict(list)
    빠짐 = False
    for 줄 in 파일["행"]:
        열쇠 = tuple(줄["식별값"])
        if any(v is None for v in 열쇠):
            빠짐 = True
            곳 = f'{줄["시트"]} {줄["번호"]}행'
            결과.append(["비교 불가", 파일명, None, None if 이번 else 곳, 곳 if 이번 else None,
                        None, None, None, "식별 열 값이 비었거나 올바르지 않습니다"])
        else:
            묶음[열쇠].append(줄)
    return 묶음, 빠짐


def 행비교(전, 후):
    전문제 = {(k, json.dumps(c, ensure_ascii=False)): 이유 for k, c, 이유 in 전["문제"]}
    후문제 = {(k, json.dumps(c, ensure_ascii=False)): 이유 for k, c, 이유 in 후["문제"]}
    for 항목 in sorted(전문제.keys() | 후문제.keys()):
        전이유, 후이유 = 전문제.get(항목), 후문제.get(항목)
        상태 = "남은 오류" if 전이유 and 후이유 else "해결된 오류" if 전이유 else "새 오류"
        yield 상태, 항목[0], 전이유, 후이유
    for 열 in 전["값"]:
        if 열 in 후["값"] and 전["값"][열] != 후["값"][열]:
            yield "값 변경", 열, 전["값"][열], 후["값"][열]


def 비교표(지난, 기록):
    if 지난 is None or not (지난 / 비교기록이름).is_file():
        return [["비교 기준 저장", None, None, None, None, None, None, None, "다음 취합부터 이 결과와 비교합니다"]]
    try:
        전 = json.loads((지난 / 비교기록이름).read_text(encoding="utf-8"))
        후 = json.loads(기록)
        if 전["설정"] != 후["설정"] or not 전["별칭"].items() <= 후["별칭"].items():
            return [["비교 기준 저장", None, None, None, None, None, None, None, "취합 규칙이 바뀌어 새 비교 기준을 저장했습니다"]]
        더함 = [f"{별} → {열}" for 별, 열 in 후["별칭"].items() if 별 not in 전["별칭"]]
        더한이름 = f". 그 뒤 규칙에 더한 이름: {', '.join(더함)}" if 더함 else ""
        결과 = 파일비교(전["파일"], 후["파일"])
    except (OSError, ValueError, KeyError, TypeError, AttributeError):
        return [["비교 불가", None, None, None, None, None, None, None, "이전 비교 기록을 읽지 못해 새 기준을 저장했습니다"]]
    기준 = ["비교 기준", None, None, None, None, None, None, None, 지난.name + 더한이름]
    return [기준, *결과] if 결과 else [기준, ["변경 없음", None, None, None, None, None, None, None, None]]


def 파일비교(전, 후):
    결과 = []
    중복불확실 = 전.keys() != 후.keys() or any(
        f["읽지못함"] or f["누락"] or set(f["다른시트"]) & set(다른.get(이름, {}).get("읽은시트", ()))
        for 파일들, 다른 in ((전, 후), (후, 전)) for 이름, f in 파일들.items())
    for 이름 in sorted(전.keys() | 후.keys()):
        a, b = 전.get(이름), 후.get(이름)
        이유 = ("이전 회차에 같은 이름의 파일이 없습니다" if a is None else "이번 회차에 같은 이름의 파일이 없습니다" if b is None
              else a["읽지못함"] or b["읽지못함"])
        if 이유:
            결과.append(["비교 불가", 이름, None, None, None, None, None, None, 이유])
            continue
        앞, 앞빠짐 = 식별값묶기(a, False, 이름, 결과)
        뒤, 뒤빠짐 = 식별값묶기(b, True, 이름, 결과)
        앞누락 = bool(a["누락"] or set(a["다른시트"]) & set(b["읽은시트"]))
        뒤누락 = bool(b["누락"] or set(b["다른시트"]) & set(a["읽은시트"]))
        if 앞누락 or 뒤누락:
            결과.append(["비교 불가", 이름, None, None, None, None, None, None, "일부 시트를 읽지 못했습니다"])
        열바뀜 = defaultdict(int)   # (상태, 이전 시트, 이번 시트, 열) → 값이 적혀 있던 행 수
        열변화자리 = len(결과)
        for 열쇠 in dict.fromkeys([*앞, *뒤]):
            전행, 후행 = 앞.get(열쇠, []), 뒤.get(열쇠, [])
            식별값 = str(열쇠[0]) if len(열쇠) == 1 else json.dumps(열쇠, ensure_ascii=False)
            전위치, 후위치 = [", ".join(f'{줄["시트"]} {줄["번호"]}행' for 줄 in 행들) or None for 행들 in (전행, 후행)]
            위치들 = [이름, 식별값, 전위치, 후위치]
            if len(전행) > 1 or len(후행) > 1:
                결과.append(["비교 불가", *위치들, None, None, None, "파일 안에 같은 식별값이 여러 행에 있습니다"])
            elif not 전행 or not 후행:
                불확실 = (앞빠짐 or 앞누락) if not 전행 else (뒤빠짐 or 뒤누락)
                상태 = "비교 불가" if 불확실 else "추가 행" if not 전행 else "삭제 행"
                결과.append([상태, *위치들, None, None, None, "상대 회차에 식별 불가 행이나 읽지 못한 시트가 있습니다" if 불확실 else None])
            else:
                전줄, 후줄 = 전행[0], 후행[0]
                for 상태, 있던줄, 없는줄 in (("열 사라짐", 전줄, 후줄), ("열 추가", 후줄, 전줄)):
                    for 열, 값 in 있던줄["값"].items():
                        if 열 not in 없는줄["값"]:
                            열바뀜[상태, 전줄["시트"], 후줄["시트"], 열] += not 빈값(값)
                for 상태, 항목, 전값, 후값 in 행비교(전줄, 후줄):
                    if 항목 == "중복" and 상태 in ("해결된 오류", "새 오류") and 중복불확실:
                        결과.append(["비교 불가", *위치들, 항목, 전값, 후값, "회차 간 중복 검사 범위가 달라졌습니다"])
                    else:
                        결과.append([상태, *위치들, 항목, 전값, 후값, None])
        결과[열변화자리:열변화자리] = [
            [상태, 이름, None, 전시트, 후시트, 열, *((글, None) if 상태 == "열 사라짐" else (None, 글)), None]
            for (상태, 전시트, 후시트, 열), 수 in 열바뀜.items() for 글 in [f"값이 적힌 행 {수}개"]]
    return 결과


def 저장하기(폴더: Path, 파일들: list, 규: 규칙):
    이름들 = [c.이름 for c in 규.열]
    통과, 확인, 현황, 요청 = [], [], [], {}
    for f in 파일들:
        통과수 = 0
        for 줄 in f.행들:
            if f.문제 or 줄.시트문제 or 줄.문제:
                종류 = (["파일"] if f.문제 else []) + (["시트"] if 줄.시트문제 else []) + [k for k, _ in 줄.문제]
                이유 = f.문제 + 줄.시트문제 + [s for _, s in 줄.문제]
                확인.append([", ".join(dict.fromkeys(종류)), " / ".join(이유), f.이름, 줄.시트, 줄.번호,
                           *(줄.원본.get(c) for c in 이름들), 줄.기타 or None])
            else:
                통과수 += 1
                통과.append([*(줄.값.get(c) for c in 이름들), f.이름, 줄.시트, 줄.번호])
        고칠곳 = [f"- {위치(줄, f.여러시트)}: {s}." for 줄 in f.행들 for _, s in 줄.문제]
        상태 = "제외" if f.제외 else "읽지 못함" if f.건너뜀 else "확인 필요" if f.문제 or f.시트문제 or 고칠곳 else "완료"
        뺀말 = [f"합계 행 {', '.join(str(n) for _, n in f.뺀행)}행을 뺐습니다"] if f.뺀행 else []
        if f.뺀행 and f.여러시트:
            뺀말 = ["합계 행을 뺐습니다: " + ", ".join(f"'{시트}' 시트 {n}행" for 시트, n in f.뺀행)]
        if f.없음행:
            뺀말.append("내역 없음 행을 뺐습니다: " + ", ".join(
                f"'{시트}' 시트 {n}행" if len({t for t, _ in f.없음행}) > 1 or f.여러시트 else f"{n}행" for 시트, n in f.없음행))
        현황.append([f.제출처 or None, 규.제출처.get(f.제출처) or None, f.이름, 상태, f.읽은행, 통과수,
                   f.읽은행 - 통과수, len(f.뺀행) + len(f.없음행), " / ".join(([f.건너뜀] if f.건너뜀 else []) + f.문제 + f.시트문제 + f.알림 + 뺀말) or None])
        if 상태 in ("읽지 못함", "확인 필요"):
            인사 = f"{규.제출처[f.제출처]} 님, " if 규.제출처.get(f.제출처) else ""
            전체 = [f"- {s}." for s in ([f.건너뜀] if f.건너뜀 else []) + f.문제 + f.시트문제]
            요청[f.이름] = "\n".join([f"{인사}{f.이름}에서 확인할 곳이 있습니다.", *전체, *고칠곳,
                                  "고친 파일을 같은 이름으로 다시 보내 주세요.", ""])
    낸곳 = {f.제출처 for f in 파일들}
    미제출 = [곳 for 곳 in 규.제출처 if 곳 not in 낸곳]
    현황 += [[곳, 규.제출처[곳] or None, None, "미제출", 0, 0, 0, 0, None] for 곳 in 미제출]

    읽은 = sum(f.읽은행 for f in 파일들)
    if 읽은 != len(통과) + len(확인):
        raise 안내오류(f"읽은 행({읽은})과 결과의 행({len(통과)} + {len(확인)})이 달라 저장하지 않았습니다.")

    wb = Workbook()
    시트쓰기(wb.active, [*이름들, "원래 파일", "시트", "행 번호"], 통과)
    wb.active.title = "취합"
    시트쓰기(wb.create_sheet("확인 필요"), ["문제 종류", "이유", "원래 파일", "시트", "행 번호", *이름들, "규칙에 없는 열"], 확인)
    시트쓰기(wb.create_sheet("제출 현황"), ["제출처", "담당자", "파일", "상태", "읽은 행", "통과한 행", "확인할 행", "뺀 행", "이유"], 현황)

    저장폴더 = 폴더 / "결과"
    기록 = 비교기록(파일들, 규) if 규.비교열 else None
    if 기록 is not None:
        시트쓰기(wb.create_sheet("재제출 비교"), ["상태", "파일", "식별값", "이전 위치", "이번 위치", "항목", "이전 값·오류", "이번 값·오류", "이유"],
             비교표(지난결과(저장폴더), 기록))
    저장폴더.mkdir(exist_ok=True)
    바탕 = 저장폴더 / f"{dt.datetime.now():%Y-%m-%d_%H%M%S}"
    with tempfile.TemporaryDirectory(dir=저장폴더, prefix=".저장-") as 임시:
        준비 = Path(임시) / "결과"
        (준비 / "요청문").mkdir(parents=True)
        wb.save(준비 / "취합결과.xlsx")
        if 기록 is not None:
            (준비 / 비교기록이름).write_text(기록, encoding="utf-8")
        같은줄기 = Counter(Path(이름).stem for 이름 in 요청)
        for 이름, 글 in 요청.items():
            줄기 = Path(이름).stem if 같은줄기[Path(이름).stem] == 1 else 이름
            (준비 / "요청문" / f"{줄기}.txt").write_text(글, encoding="utf-8")
        결과, n = 바탕, 2
        while True:
            try:
                if 결과.exists():
                    raise FileExistsError(결과)
                준비.rename(결과)
                break
            except OSError:
                if not 결과.exists():
                    raise
                결과, n = 바탕.with_name(f"{바탕.name}_{n}"), n + 1
    return 결과, {"파일": len(파일들), "읽은 행": 읽은, "통과": len(통과), "확인 필요": len(확인), "내역 없음": sum(len(f.없음행) for f in 파일들),
                "읽지 못한 파일": sum(bool(f.건너뜀) for f in 파일들), "미제출": len(미제출)}, 요청


# ── 명령 ───────────────────────────────────────────────────

def 입력읽기(폴더: Path):
    규 = 규칙읽기(폴더 / "규칙.xlsx")
    경로들 = 받은파일목록(폴더 / "받은파일")
    if not 경로들:
        raise 안내오류(f"{폴더 / '받은파일'} 폴더가 비어 있습니다. 취합할 파일을 넣어 주세요.")
    return 규, 경로들


def 취합(폴더: Path):
    """결과 폴더, 건수, 파일별 요청문, 읽은 파일들을 돌려준다."""
    규, 경로들 = 입력읽기(폴더)
    파일들 = [파일읽기(p, 규) for p in 경로들]
    제출처찾기(파일들, 규)
    검사하기(파일들, 규)
    결과, 수, 요청 = 저장하기(폴더, 파일들, 규)
    return 결과, 수, 요청, 파일들


def 실행(폴더: Path) -> Path:
    결과, 수, _, 파일들 = 취합(폴더)
    print("취합을 마쳤습니다.")
    for 이름, n in 수.items():
        print(f"  {이름}: {n:,}")
    if 못함 := sum(f.비교못함 for f in 파일들):
        print(f"주의: 파일 {못함}개는 전체나 일부가 중복 비교에서 빠졌습니다. 고친 뒤 다시 실행해야 중복 확인이 끝납니다.")
    for _, 안내 in 안맞는시트([시트 for f in 파일들 for 시트 in f.모든시트], 규칙읽기(폴더 / "규칙.xlsx")):
        print(f"주의: {안내}")
    print(f"결과: {결과}")
    return 결과


def 열기(경로: Path):
    if sys.platform == "win32":
        os.startfile(경로)
    else:
        subprocess.run(["open" if sys.platform == "darwin" else "xdg-open", str(경로)], check=False)


def 끌어온경로(글: str) -> Path:
    """창에 끌어다 놓으면 맥은 빈칸 앞에 \\를, 윈도우는 앞뒤에 따옴표를 붙인다."""
    글 = 글.strip()
    if not Path(글).expanduser().is_file():
        if sys.platform == "win32":
            글 = 글.strip('"')
        else:
            try:
                글 = " ".join(shlex.split(글))
            except ValueError:   # 짝이 안 맞는 따옴표
                pass
    return Path(글).expanduser()


def 새소재(바탕: Path):
    while True:
        글 = input("취합할 엑셀 파일 하나를 이 창으로 끌어다 놓고 엔터를 누르세요(그냥 엔터를 누르면 끝냅니다): ")
        if not 글.strip():
            return print("만들지 않고 끝냅니다.")
        양식 = 끌어온경로(글)
        try:
            if not 양식.is_file():
                raise 안내오류(f"파일을 찾지 못했습니다: {양식}")
            if 양식.suffix.lower() != ".xlsx":
                raise 안내오류(f"{양식.name}은(는) .xlsx 파일이 아닙니다. 엑셀에서 '다른 이름으로 저장'을 눌러 .xlsx로 바꿔 주세요.")
            제목 = 양식제목(양식)
            break
        except 안내오류 as e:
            print(f"{e}\n")
    while True:
        이름 = unicodedata.normalize("NFC", input("소재 이름을 적어 주세요. 예: 비품신청 (그냥 엔터를 누르면 끝냅니다): ")).strip()
        if not 이름:
            return print("만들지 않고 끝냅니다.")
        있는것 = {정리(p.name).casefold() for p in 바탕.iterdir()} if 바탕.is_dir() else set()
        if 이름.startswith(".") or re.search(r'[/\\:*?"<>|\x00-\x1f]', 이름):
            print('이름에 / \\ : * ? " < > | 는 쓸 수 없고, 점으로 시작할 수 없습니다.\n')
        elif 정리(이름).casefold() in 있는것:
            print(f"'{이름}'은(는) 이미 있습니다. 다른 이름을 적어 주세요.\n")
        else:
            break
    폴더 = 바탕 / 이름
    print()
    초안저장(제목, 폴더)
    print("""
다음에 할 일
  1. 열린 규칙.xlsx의 '열' 시트에서 종류(글자, 숫자, 날짜)와 필수를 고르고 저장합니다.
  2. 열린 받은파일 폴더에 취합할 엑셀을 모두 넣습니다.
  3. 취합하기를 다시 더블클릭하고 이 소재의 번호를 고릅니다.""")
    열기(폴더 / "받은파일")
    열기(폴더 / "규칙.xlsx")


def 골라서실행():
    여기 = Path(__file__).resolve().parent
    폴더들 = sorted({p.parent for 꼴 in ("*/규칙.xlsx", "*/*/규칙.xlsx") for p in 여기.glob(꼴)})
    print("취합할 작업 폴더의 번호를 입력해 주세요.")
    print("  0. 새 소재 추가하기")
    for i, p in enumerate(폴더들, 1):
        print(f"  {i}. {p.relative_to(여기)}")
    print("  사전 점검은 '점검 번호', 승인한 열 반영은 '반영 번호'를 입력하세요.")
    답 = " ".join(input("번호 또는 명령: ").split())
    if 답 == "0":
        return 새소재(여기 / "내작업")
    명령, _, 번호 = 답.rpartition(" ")
    if 명령 not in ("", "점검", "반영") or not (번호.isdecimal() and 1 <= int(번호) <= len(폴더들)):
        raise 안내오류("목록에 있는 번호가 아닙니다.")
    폴더 = 폴더들[int(번호) - 1]
    if 명령 == "반영":
        매핑반영(폴더)
    else:
        열기(점검(폴더) if 명령 == "점검" else 실행(폴더))


def main(인자: list) -> int:
    try:
        if not 인자:
            골라서실행()
        elif 인자[0] == "실행" and len(인자) == 2:
            실행(Path(인자[1]))
        elif 인자[0] == "점검" and len(인자) == 2:
            점검(Path(인자[1]))
        elif 인자[0] == "반영" and len(인자) == 2:
            매핑반영(Path(인자[1]))
        elif 인자[0] == "초안" and len(인자) == 3:
            초안만들기(Path(인자[1]), Path(인자[2]))
        else:
            print(__doc__)
            return 2
    except 안내오류 as e:
        print(e)
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main([unicodedata.normalize("NFC", a) if i == 0 else a for i, a in enumerate(sys.argv[1:])]))
