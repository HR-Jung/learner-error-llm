# -*- coding: utf-8 -*-
"""
오류 태깅용 엑셀 양식 만들기
------------------------------------------------
표본: 6명(B, D, E, G, H, I) × 공통 텍스트 2~8 = 42개 파일
각 파일을 문장 단위로 나누어 한 문장 = 한 줄로 엑셀에 넣고,
오류 정보를 입력할 열과 드롭다운 목록을 만들어 줍니다.

사용법 (코랩):
    !python make_tagging_sheet.py "raw data"

결과: tagging_sheet.xlsx
    - 태깅 시트 : 문장별 한 줄 + 입력 열
    - 태그설명 시트 : 범주·하위범주·표층유형 설명
"""

import sys
import re
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.styles import Alignment, Font, PatternFill

# ---------------------------------------------------------------
# 1. 표본 설정
# ---------------------------------------------------------------
LEARNERS = ["B", "D", "E", "G", "H", "I"]
TEXTS = [2, 3, 4, 5, 6, 7, 8]
SEMESTER = 2

RU_WORD = re.compile(r"[А-Яа-яЁё]+(?:-[А-Яа-яЁё]+)*")

# 문장 나누기: 마침표·물음표·느낌표·말줄임표 뒤에 공백이 오고,
# 그다음이 대문자(키릴/라틴) 또는 따옴표·숫자로 시작하면 문장 경계로 봄.
# → 'т.е. в' 처럼 뒤에 소문자가 오는 약어에서는 잘리지 않음.
SENT_SPLIT = re.compile(r"(?<=[.!?…])\s+(?=[А-ЯЁA-Z«\"0-9])")

# ---------------------------------------------------------------
# 2. 태그 목록 (A안: 격·일치 중심, 그 밖의 문법 오류는 '기타'로만 표시)
# ---------------------------------------------------------------
TAGS = {
    "범주": ["격", "일치", "기타문법"],
    "하위범주": [
        "격-동사지배", "격-전치사지배", "격-형용사·명사지배", "격-수량표현",
        "격-부정생격", "격-기타",
        "일치-성", "일치-수", "일치-격", "일치-주어술어",
        "기타-상", "기타-시제", "기타-전치사선택", "기타-어순", "기타-그외",
    ],
    "표층유형": ["생략", "첨가", "오형성", "어순"],
    "자기수정": ["없음", "수정성공", "수정실패"],
}

TAG_HELP = [
    ("범주", "격", "명사·대명사·형용사의 격 형태가 문법적으로 요구되는 격과 다름"),
    ("범주", "일치", "수식어-명사, 주어-술어 사이 성·수·격 일치 위반"),
    ("범주", "기타문법", "이번 연구 범위 밖의 문법 오류 (빈도만 기록)"),
    ("하위범주", "격-동사지배", "예: *помогать друга → другу"),
    ("하위범주", "격-전치사지배", "예: *с друг → с другом"),
    ("하위범주", "격-수량표현", "예: *пять студенты → студентов"),
    ("하위범주", "격-부정생격", "예: *нет проблема → проблемы"),
    ("하위범주", "일치-성", "예: *новый страна → новая"),
    ("하위범주", "일치-주어술어", "예: *Россия заявил → заявила"),
    ("표층유형", "생략", "필요한 요소(어미, 전치사 등)가 빠짐"),
    ("표층유형", "첨가", "불필요한 요소가 들어감"),
    ("표층유형", "오형성", "형태는 있으나 잘못된 형태를 선택함 (대부분의 격·일치 오류)"),
    ("표층유형", "어순", "요소의 순서가 잘못됨"),
    ("자기수정", "수정성공", "발화 중 학습자가 스스로 고쳐 올바른 형태에 도달함"),
    ("자기수정", "수정실패", "고치려 했으나 여전히 틀림"),
    ("작성법", "한 문장에 오류 여러 개", "해당 줄을 복사해 아래에 붙여 넣고 오류마다 한 줄씩 입력"),
]

INPUT_COLS = ["오류형태", "수정형태", "범주", "하위범주", "표층유형", "자기수정", "메모"]


def read_text(path: Path) -> str:
    for enc in ("utf-8-sig", "cp1251", "cp949"):
        try:
            return path.read_text(encoding=enc)
        except UnicodeDecodeError:
            continue
    return ""


def find_file(folder: Path, learner: str, no: int):
    """B-2-3.txt 또는 확장자 없는 B-2-3 을 찾음"""
    for name in (f"{learner}-{SEMESTER}-{no}.txt", f"{learner}-{SEMESTER}-{no}"):
        hits = list(folder.rglob(name))
        if hits:
            return hits[0]
    return None


def main():
    folder = Path(sys.argv[1]) if len(sys.argv) > 1 else Path("raw data")

    rows, missing = [], []
    for learner in LEARNERS:
        for no in TEXTS:
            f = find_file(folder, learner, no)
            if f is None:
                missing.append(f"{learner}-{SEMESTER}-{no}")
                continue
            text = read_text(f)
            # 줄바꿈을 공백으로 바꾼 뒤 문장 단위로 자름
            flat = re.sub(r"\s+", " ", text).strip()
            sentences = [s.strip() for s in SENT_SPLIT.split(flat) if s.strip()]
            for i, s in enumerate(sentences, start=1):
                rows.append({
                    "ID": f"{learner}-{SEMESTER}-{no}-{i:03d}",   # 예: B-2-3-007
                    "학습자": learner,
                    "텍스트": no,
                    "문장번호": i,
                    "문장": s,
                    "어절수": len(RU_WORD.findall(s)),
                    **{c: "" for c in INPUT_COLS},
                })

    if missing:
        print(f"찾지 못한 파일: {missing}")

    df = pd.DataFrame(rows)
    out = Path("tagging_sheet.xlsx")
    with pd.ExcelWriter(out) as xw:
        df.to_excel(xw, sheet_name="태깅", index=False)
        pd.DataFrame(TAG_HELP, columns=["구분", "태그", "설명"]).to_excel(
            xw, sheet_name="태그설명", index=False)
        # 드롭다운 목록 원본을 숨김 시트에 저장
        pd.DataFrame({k: pd.Series(v) for k, v in TAGS.items()}).to_excel(
            xw, sheet_name="목록", index=False)

    # ---------------------------------------------------------------
    # 3. 엑셀 꾸미기: 드롭다운, 열 너비, 줄바꿈, 틀 고정
    # ---------------------------------------------------------------
    wb = load_workbook(out)
    ws = wb["태깅"]
    lists = wb["목록"]
    lists.sheet_state = "hidden"            # 목록 시트는 숨김

    headers = [c.value for c in ws[1]]
    n = ws.max_row
    for j, key in enumerate(TAGS, start=1):  # 목록 시트의 A, B, C, D 열
        col_letter = "ABCD"[j - 1]
        src = f"=목록!${col_letter}$2:${col_letter}${len(TAGS[key]) + 1}"
        dv = DataValidation(type="list", formula1=src, allow_blank=True)
        target = ws.cell(row=1, column=headers.index(key) + 1).column_letter
        dv.add(f"{target}2:{target}{n + 500}")  # 줄을 추가해도 드롭다운 유지
        ws.add_data_validation(dv)

    widths = {"ID": 14, "학습자": 7, "텍스트": 7, "문장번호": 8, "문장": 80,
              "어절수": 7, "오류형태": 18, "수정형태": 18, "범주": 10,
              "하위범주": 18, "표층유형": 10, "자기수정": 10, "메모": 30}
    for j, h in enumerate(headers, start=1):
        ws.column_dimensions[ws.cell(row=1, column=j).column_letter].width = widths.get(h, 12)
        ws.cell(row=1, column=j).font = Font(bold=True)
        if h in INPUT_COLS:   # 입력할 열은 머리글을 노란색으로
            ws.cell(row=1, column=j).fill = PatternFill("solid", fgColor="FFF2CC")
    for r in range(2, n + 1):
        ws.cell(row=r, column=headers.index("문장") + 1).alignment = Alignment(wrap_text=True, vertical="top")
    ws.freeze_panes = "F2"     # 머리글과 ID~문장 열 고정
    ws.auto_filter.ref = ws.dimensions
    wb["태그설명"].column_dimensions["B"].width = 22
    wb["태그설명"].column_dimensions["C"].width = 70
    wb.save(out)

    # 요약 출력
    print(f"문장 {len(df):,}개, 어절 {df['어절수'].sum():,}개")
    print(df.groupby("학습자").agg(문장수=("ID", "count"), 어절수=("어절수", "sum"),
                                 평균문장길이=("어절수", "mean")).round(1).to_string())
    long_ = df[df["어절수"] > 40]
    if len(long_):
        print(f"\n40어절이 넘는 긴 문장 {len(long_)}개 (구두점 누락 가능성, 확인 권장): "
              f"{long_['ID'].head(10).tolist()}")
    print(f"\n저장: {out.resolve()}")


if __name__ == "__main__":
    main()
