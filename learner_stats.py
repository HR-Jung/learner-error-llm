# -*- coding: utf-8 -*-
"""
학습자별·텍스트별 데이터 규모 확인 (파일명 규칙: 학습자-학기-텍스트번호, 예: A-2-1.txt)
------------------------------------------------------------------------------
사용법 (코랩):
    !python learner_stats.py "raw data"          # 2학기만 (기본값)
    !python learner_stats.py "raw data" 1        # 1학기만

결과:
    1) 학습자별 파일 수·어절 수
    2) 텍스트 번호 × 학습자 어절 수 표 (어떤 텍스트를 누가 수행했는지)
    3) 모든 학습자(최소 파일 수 기준 충족자)가 공통으로 수행한 텍스트 목록
    → learner_stats.csv, text_matrix.csv 로 저장
"""

import sys
import re
from pathlib import Path

import pandas as pd   # 표(데이터프레임) 계산용. 코랩에는 기본 설치되어 있음

# data_size.py와 같은 기준으로 러시아어 어절을 셉니다.
RU_WORD = re.compile(r"[А-Яа-яЁё]+(?:-[А-Яа-яЁё]+)*")

# 파일명 규칙: 대문자 학습자 기호 - 학기 숫자 - 텍스트 번호
# 예) A-2-1, D-2-22 / 하이픈 대신 밑줄(_)로 저장된 경우도 허용
NAME = re.compile(r"^([A-Z])[-_](\d)[-_](\d+)")

MIN_FILES = 5   # 이 수보다 파일이 적은 학습자는 '공통 텍스트' 계산에서 제외

# 분석 제외 학습자
EXCLUDE = {"A", "C", "F", "J"}


def read_text(path: Path) -> str:
    """data_size.py와 동일: .txt는 인코딩을 차례로 시도, .docx는 문단을 이어 붙임"""
    if path.suffix.lower() == ".txt":
        for enc in ("utf-8-sig", "cp1251", "cp949"):
            try:
                return path.read_text(encoding=enc)
            except UnicodeDecodeError:
                continue
        return ""
    if path.suffix.lower() == ".docx":
        from docx import Document
        return "\n".join(p.text for p in Document(path).paragraphs)
    return ""


def main():
    # 폴더 경로를 적지 않으면 기본값 "raw data" 폴더를 사용합니다.
    folder = Path(sys.argv[1]) if len(sys.argv) > 1 else Path("raw data")
    if not folder.is_dir():
        print(f"폴더를 찾을 수 없습니다: {folder.resolve()}")
        print('사용법: !python learner_stats.py "raw data"')
        sys.exit(1)
    semester = sys.argv[2] if len(sys.argv) > 2 else "2"   # 기본값: 2학기

    records = []      # 파일 하나당 한 줄씩 정보를 모을 리스트
    skipped = []      # 파일명 규칙에 맞지 않아 건너뛴 파일
    for f in sorted(folder.rglob("*")):
        if f.suffix.lower() not in (".txt", ".docx") or f.name.startswith("~$"):
            continue
        m = NAME.match(f.stem)          # f.stem = 확장자를 뺀 파일 이름
        if not m:
            skipped.append(f.name)
            continue
        learner, sem, text_no = m.group(1), m.group(2), int(m.group(3))
        if sem != semester:             # 원하는 학기가 아니면 건너뜀
            continue
        if learner in EXCLUDE:          # 제외 학습자는 읽지도 않음
            continue
        records.append({
            "learner": learner,
            "text_no": text_no,
            "file": f.name,
            "ru_tokens": len(RU_WORD.findall(read_text(f))),
        })

    if not records:
        print(f"{semester}학기 파일을 찾지 못했습니다. 파일명 규칙(A-2-1)을 확인하세요.")
        sys.exit(1)

    df = pd.DataFrame(records)

    # ---- 1) 학습자별 요약 ----
    by_learner = (df.groupby("learner")
                    .agg(files=("file", "count"),
                         tokens=("ru_tokens", "sum"),
                         mean_tokens=("ru_tokens", "mean"))
                    .round(1))
    print(f"\n=== {semester}학기 학습자별 규모 ===")
    print(by_learner.to_string())
    print(f"\n합계: 학습자 {len(by_learner)}명, 파일 {len(df)}개, 어절 {df.ru_tokens.sum():,}")

    # ---- 2) 텍스트 번호 × 학습자 표 ----
    # pivot_table: 행=텍스트 번호, 열=학습자, 칸=어절 수 (수행하지 않았으면 빈칸)
    matrix = df.pivot_table(index="text_no", columns="learner",
                            values="ru_tokens", aggfunc="sum").astype("Int64")
    # astype("Int64"): 빈칸을 허용하는 정수형. 5.0 대신 5로 표시됩니다.
    print("\n=== 텍스트 번호 × 학습자 어절 수 ===")
    print(matrix.astype("object").fillna("-").to_string())  # 빈칸을 '-'로 표시

    # ---- 3) 공통 텍스트 찾기 ----
    main_learners = by_learner[by_learner.files >= MIN_FILES].index.tolist()
    common = matrix[main_learners].dropna()     # 한 명이라도 빈칸이면 제외
    print(f"\n분석 대상 학습자(파일 {MIN_FILES}개 이상): {', '.join(main_learners)}")
    excluded = sorted(set(by_learner.index) - set(main_learners))
    if excluded:
        print(f"제외된 학습자(파일 수 부족): {', '.join(excluded)}")
    print(f"모두가 수행한 공통 텍스트 {len(common)}개: {common.index.tolist()}")
    print(f"공통 텍스트 전체 어절 수: {int(common.values.sum()):,}")
    print("공통 텍스트별 어절 수 합계:")
    print(common.sum(axis=1).astype(int).to_string())

    if skipped:
        print(f"\n파일명 규칙에 맞지 않아 건너뛴 파일 {len(skipped)}개: {skipped[:10]}")

    # ---- 저장 ----
    by_learner.to_csv("learner_stats.csv", encoding="utf-8-sig")
    matrix.to_csv("text_matrix.csv", encoding="utf-8-sig")
    print("\n저장: learner_stats.csv, text_matrix.csv")


if __name__ == "__main__":
    main()
