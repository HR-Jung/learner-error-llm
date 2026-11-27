# -*- coding: utf-8 -*-
"""
두 번 실행한 결과를 합쳐서 보기
------------------------------------------------
입력:
    consistency.xlsx        (llm_run2.py 결과: '1차만' 시트에 1차 검증 구분이 들어 있음)
    run2_only_verify.xlsx   (2차에만 표시된 항목을 연구자가 검증한 파일)
    tagging_sheet_llm_verified.xlsx  (1차 결과 + 검증)

사용법 (코랩):
    !python two_run_analysis.py consistency.xlsx run2_only_verify.xlsx tagging_sheet_llm_verified.xlsx

결과: two_run_summary.xlsx
    1차 / 2차 / 공통(두 번 모두) / 합집합(한 번이라도) 각각의 표시 수, 실제 오류 수, 정밀도
"""
import math
import sys

import pandas as pd

LEARNERS = ["B", "D", "G", "H", "I"]


def wilson(k, n, z=1.96):
    p = k / n
    c = p + z * z / (2 * n); h = z * math.sqrt(p * (1 - p) / n + z * z / (4 * n * n)); d = 1 + z * z / n
    return f"{(c - h) / d:.3f}~{(c + h) / d:.3f}"


def label(df, verdict_col, memo_col="메모"):
    """검증 값을 네 가지로 정리: 실제 / 오탐 / 전사 / 중복"""
    memo = df[memo_col].fillna("").astype(str).str.upper().str.replace(" ", "")
    v = df[verdict_col].fillna("").astype(str).str.strip()
    out = v.map({"정확": "실제", "분류수정": "실제", "오탐": "오탐", "중복": "중복", "오탐(전사)": "전사"})
    out[(v == "오탐") & memo.str.startswith(("STT", "전사오류"))] = "전사"
    return out


def main():
    cons, v2, ver = sys.argv[1], sys.argv[2], sys.argv[3]

    # 1차 전체 (검증 포함), 중복 표시는 제외
    r1 = pd.read_excel(ver, sheet_name="태깅")
    r1 = r1[r1["LLM_하위범주"].notna() & r1["학습자"].isin(LEARNERS)].copy()
    r1["구분"] = label(r1, "검증")
    r1 = r1[r1["구분"] != "중복"]

    # 1차에만 나온 것 (2차에서 사라진 것)
    only1 = pd.read_excel(cons, sheet_name="1차만")
    only1["구분"] = only1["구분"].map({"정확": "실제", "분류수정": "실제", "오탐": "오탐", "오탐(전사)": "전사"})

    # 2차에만 나온 것 (새로 검증)
    only2 = pd.read_excel(v2, sheet_name="2차만")
    if only2["판정"].isna().any():
        sys.exit(f"판정이 빈 줄: {only2.loc[only2['판정'].isna(), 'ID'].tolist()}")
    only2["구분"] = label(only2, "판정")
    only2 = only2[only2["구분"] != "중복"]

    def counts(s):
        c = s.value_counts()
        return {k: int(c.get(k, 0)) for k in ("실제", "오탐", "전사")}

    c1, c_only1, c_only2 = counts(r1["구분"]), counts(only1["구분"]), counts(only2["구분"])
    common = {k: c1[k] - c_only1[k] for k in c1}              # 두 번 모두 표시
    run2 = {k: common[k] + c_only2[k] for k in c1}            # 2차 전체
    union = {k: c1[k] + c_only2[k] for k in c1}               # 한 번이라도 표시

    rows = []
    for name, c in (("1차 실행", c1), ("2차 실행", run2), ("공통 (두 번 모두 표시)", common), ("합집합 (한 번이라도 표시)", union)):
        n = c["실제"] + c["오탐"]
        rows.append({"구분": name, "표시": c["실제"] + c["오탐"] + c["전사"], "실제 오류": c["실제"],
                     "오탐": c["오탐"], "오탐(전사)": c["전사"],
                     "정밀도": round(c["실제"] / n, 3), "95% 신뢰구간": wilson(c["실제"], n),
                     "합집합 실제 오류 중 비율": round(c["실제"] / union["실제"], 3)})
    table = pd.DataFrame(rows)

    n2 = c_only2["실제"] + c_only2["오탐"]
    extra = pd.DataFrame([
        ("2차에만 표시된 항목", int(len(only2))),
        ("  그중 실제 오류", c_only2["실제"]),
        ("  그중 오탐 / 전사 문제", f"{c_only2['오탐']} / {c_only2['전사']}"),
        ("  정밀도", f"{round(c_only2['실제'] / n2, 3)} ({wilson(c_only2['실제'], n2)})"),
        ("1차에만 표시된 실제 오류 (2차에서 사라짐)", c_only1["실제"]),
        ("2차를 더해 늘어난 실제 오류", f"{c1['실제']} → {union['실제']} (+{round(c_only2['실제'] / c1['실제'] * 100, 1)}%)"),
    ], columns=["항목", "값"])
    by_conf = pd.crosstab(only2["LLM_확신도"], only2["구분"])

    with pd.ExcelWriter("two_run_summary.xlsx") as xw:
        table.to_excel(xw, sheet_name="요약", index=False)
        extra.to_excel(xw, sheet_name="요약", startrow=len(table) + 2, index=False)
        by_conf.to_excel(xw, sheet_name="요약", startrow=len(table) + len(extra) + 5)
    pd.set_option("display.width", 220)
    print(table.to_string(index=False)); print("\n", extra.to_string(index=False)); print("\n", by_conf.to_string())
    print("\n저장: two_run_summary.xlsx")


if __name__ == "__main__":
    main()
