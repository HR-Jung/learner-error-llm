# -*- coding: utf-8 -*-
"""
실제 전사 파일을 기준으로 데이터 목록(엑셀)을 새로 만드는 스크립트
-------------------------------------------------------------------
파일명 규칙: 학습자-학기-텍스트번호 (예: B-2-7.txt)
            텍스트 번호가 같으면 같은 원문

사용법 (코랩):
    !python make_data_list.py "raw data"        # 2학기 (기본값)

결과: data_list.xlsx (시트 4개)
    1. 파일목록      : 파일 하나당 한 줄 (학습자, 텍스트 번호, 어절 수, 확장자 문제 여부)
    2. 학습자x텍스트 : 행=텍스트 번호, 열=학습자, 칸=어절 수
    3. 학습자별요약  : 학습자별 파일 수, 어절 수
    4. 공통텍스트    : 학습자 수별로 텍스트 번호 정리 (6명 공통, 5명 공통 ...)
"""

import sys
import re
from pathlib import Path

import pandas as pd

RU_WORD = re.compile(r"[А-Яа-яЁё]+(?:-[А-Яа-яЁё]+)*")

# 파일명 전체가 규칙과 일치해야 함: 학습자-학기-번호 (+ 선택적으로 .txt / .docx)
NAME = re.compile(r"^([A-Z])[-_](\d)[-_](\d+)(\.txt|\.docx)?$", re.IGNORECASE)

# 분석 제외 학습자
EXCLUDE = {"A", "C", "F", "J"}


def read_text(path: Path) -> str:
    """확장자가 없는 파일은 텍스트 파일로 간주하고 읽습니다."""
    if path.suffix.lower() == ".docx":
        from docx import Document
        return "\n".join(p.text for p in Document(path).paragraphs)
    for enc in ("utf-8-sig", "cp1251", "cp949"):
        try:
            return path.read_text(encoding=enc)
        except UnicodeDecodeError:
            continue
    return ""


def main():
    folder = Path(sys.argv[1]) if len(sys.argv) > 1 else Path("raw data")
    semester = sys.argv[2] if len(sys.argv) > 2 else "2"
    if not folder.is_dir():
        print(f"폴더를 찾을 수 없습니다: {folder.resolve()}")
        sys.exit(1)

    records, unmatched = [], []
    for f in sorted(folder.rglob("*")):
        if not f.is_file() or f.name.startswith(("~$", ".")):
            continue                     # 폴더, 임시 파일, 숨김 파일은 건너뜀
        m = NAME.match(f.name)
        if not m:
            unmatched.append(f.name)     # 규칙에 안 맞는 파일은 따로 보고
            continue
        learner, sem, no, ext = m.group(1).upper(), m.group(2), int(m.group(3)), m.group(4)
        if sem != semester or learner in EXCLUDE:
            continue
        records.append({
            "learner": learner,
            "text_no": no,
            "file": f.name,
            "ru_tokens": len(RU_WORD.findall(read_text(f))),
            # 확장자가 없으면 표시해 둠 → 나중에 .txt를 붙여 주는 것이 좋음
            "note": "확장자 없음" if ext is None else "",
        })

    df = pd.DataFrame(records).sort_values(["learner", "text_no"])

    # 시트 2: 학습자 x 텍스트 표
    matrix = df.pivot_table(index="text_no", columns="learner",
                            values="ru_tokens", aggfunc="sum").astype("Int64")
    # 각 텍스트를 몇 명이 수행했는지 열 추가
    matrix["학습자수"] = matrix.notna().sum(axis=1)

    # 시트 3: 학습자별 요약
    summary = df.groupby("learner").agg(
        파일수=("file", "count"), 어절수=("ru_tokens", "sum"),
        평균어절=("ru_tokens", "mean")).round(1)
    summary.loc["합계"] = [summary.파일수.sum(), summary.어절수.sum(),
                         round(df.ru_tokens.mean(), 1)]
    summary = summary.astype({"파일수": int, "어절수": int})  # 14.0 → 14

    # 시트 4: 공통 텍스트 (몇 명이 수행했는지 기준으로 묶기)
    learners = [c for c in matrix.columns if c != "학습자수"]
    common_rows = []
    for k in sorted(matrix["학습자수"].unique(), reverse=True):
        sub = matrix[matrix["학습자수"] == k]
        common_rows.append({
            "수행 학습자 수": int(k),
            "텍스트 번호": ", ".join(map(str, sub.index)),
            "텍스트 개수": len(sub),
            "어절 합계": int(sub[learners].sum().sum()),
        })
    common = pd.DataFrame(common_rows)

    # 엑셀 저장: 시트 4개를 한 파일에
    out = Path("data_list.xlsx")
    with pd.ExcelWriter(out) as xw:
        df.to_excel(xw, sheet_name="파일목록", index=False)
        matrix.to_excel(xw, sheet_name="학습자x텍스트")
        summary.to_excel(xw, sheet_name="학습자별요약")
        common.to_excel(xw, sheet_name="공통텍스트", index=False)

    # 화면 출력
    print(summary.to_string())
    print("\n", matrix.astype("object").fillna("-").to_string())
    print("\n", common.to_string(index=False))
    no_ext = df[df.note != ""].file.tolist()
    if no_ext:
        print(f"\n확장자 없는 파일 {len(no_ext)}개 (읽기는 했음, .txt 붙이기 권장): {no_ext}")
    if unmatched:
        print(f"\n파일명 규칙에 맞지 않아 제외된 파일: {unmatched}")
    print(f"\n저장: {out.resolve()}")


if __name__ == "__main__":
    main()
