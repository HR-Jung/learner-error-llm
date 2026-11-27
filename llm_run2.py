# -*- coding: utf-8 -*-
"""
2차 실행 + 실행 간 일관성 계산
------------------------------------------------
1차와 똑같은 모델·프롬프트·입력으로 한 번 더 실행하고,
두 실행이 표시한 오류가 얼마나 겹치는지 계산합니다.

필요한 파일 (같은 폴더):
    llm_pretag.py                    (1차에 쓴 스크립트: 모델·프롬프트를 그대로 가져옴)
    tagging_sheet_input.xlsx         (1차와 같은 입력 문장)
    tagging_sheet_llm_verified.xlsx  (1차 결과 + 검증)

사용법 (코랩):
    !python llm_run2.py

결과:
    llm_raw_run2/      2차 실행 원본 응답 (파일별 JSON, 다시 실행하면 건너뜀)
    consistency.xlsx   일관성 지표와 목록
"""

import json
import re
import sys
import time
from pathlib import Path

import pandas as pd

import llm_pretag as base     # 1차 스크립트의 MODEL, SYSTEM_PROMPT, SCHEMA, 호출 함수를 그대로 사용

LEARNERS = ["B", "D", "G", "H", "I"]          # 분석 대상 5명
RAW2 = Path("llm_raw_run2")
VERIFIED = "tagging_sheet_llm_verified.xlsx"

RU_WORD = re.compile(r"[А-Яа-яЁё]+(?:-[А-Яа-яЁё]+)*")
STOP = {"и", "в", "на", "с", "к", "о", "по", "для", "что", "не", "а", "но", "из", "за", "от", "у"}


def words(s) -> set:
    return {w.lower().replace("ё", "е") for w in RU_WORD.findall(str(s))}


def overlap(a, b) -> int:
    """두 오류형태에 겹치는 단어가 있는지 (compare_gold_llm.py와 같은 기준)"""
    wa, wb = words(a), words(b)
    content = (wa & wb) - STOP
    if content:
        return len(content)
    if (wa and wa <= STOP and wa & wb) or (wb and wb <= STOP and wa & wb):
        return 1
    return 0


def run_second_pass(sents: pd.DataFrame):
    """아직 처리하지 않은 파일만 2차 실행"""
    RAW2.mkdir(exist_ok=True)
    files = list(dict.fromkeys(sents["파일"]))
    client = None
    for i, fk in enumerate(files, start=1):
        path = RAW2 / f"{fk}.json"
        if path.exists():
            continue
        client = client or base.get_client()
        try:
            res = base.tag_one_file(client, fk, sents[sents["파일"] == fk])
        except Exception as err:
            print(f"[{i}/{len(files)}] {fk}: 실패 → {err}")
            continue
        path.write_text(json.dumps(res, ensure_ascii=False, indent=1), encoding="utf-8")
        print(f"[{i}/{len(files)}] {fk}: 오류 {len(res['errors'])}개")
        time.sleep(1)
    missing = [f for f in files if not (RAW2 / f"{f}.json").exists()]
    if missing:
        sys.exit(f"처리되지 않은 파일 {len(missing)}개: {missing}\n같은 명령을 다시 실행하세요.")


def main():
    # ---- 입력 문장 (1차와 같은 파일) ----
    sents = pd.read_excel(base.INPUT_XLSX, sheet_name="태깅")
    sents = sents[sents["학습자"].isin(LEARNERS)].copy()
    sents["파일"] = sents["ID"].str.rsplit("-", n=1).str[0]
    run_second_pass(sents)

    # ---- 1차 결과 (검증 포함) ----
    v = pd.read_excel(VERIFIED, sheet_name="태깅")
    r1 = v[v["LLM_하위범주"].notna() & v["학습자"].isin(LEARNERS)].copy().reset_index(drop=True)
    r1["메모"] = r1["메모"].fillna("").astype(str)
    stt = r1["메모"].str.upper().str.replace(" ", "").str.startswith(("STT", "전사오류"))
    r1["구분"] = r1["검증"]
    r1.loc[(r1["검증"] == "오탐") & stt, "구분"] = "오탐(전사)"
    r1 = r1[r1["구분"] != "중복"].reset_index(drop=True)       # 중복 표시는 비교에서 제외

    # ---- 2차 결과 ----
    valid_ids = set(sents["ID"])
    rows = []
    for p in sorted(RAW2.glob("*.json")):
        for e in json.loads(p.read_text(encoding="utf-8"))["errors"]:
            if e["id"] in valid_ids:
                rows.append(e)
    r2 = pd.DataFrame(rows).reset_index(drop=True)

    # ---- 같은 문장 안에서 오류형태가 겹치는 것끼리 1:1로 짝짓기 ----
    cand = []
    for i, a in r1.iterrows():
        for j, b in r2[r2["id"] == a["ID"]].iterrows():
            ov = overlap(a["LLM_오류형태"], b["error_form"])
            if ov:
                cand.append((ov, i, j))
    cand.sort(reverse=True)
    u1, u2, pairs = set(), set(), []
    for ov, i, j in cand:
        if i not in u1 and j not in u2:
            u1.add(i); u2.add(j); pairs.append((i, j))
    r1["2차에도 표시"] = r1.index.isin(u1)

    # ---- 지표 ----
    n1, n2, both = len(r1), len(r2), len(pairs)
    same_sub = sum(r1.at[i, "LLM_하위범주"] == r2.at[j, "subcategory"] for i, j in pairs)
    summary = pd.DataFrame([
        ("모델", base.MODEL),
        ("1차 표시 오류 수", n1), ("2차 표시 오류 수", n2), ("두 번 모두 표시", both),
        ("1차만 표시", n1 - both), ("2차만 표시", n2 - both),
        ("일치도 = 2×공통 ÷ (1차+2차)", round(2 * both / (n1 + n2), 3)),
        ("1차 오류가 2차에도 표시된 비율", round(both / n1, 3)),
        ("공통 오류 중 하위범주 일치", f"{same_sub}/{both} = {round(same_sub / both, 3)}"),
    ], columns=["항목", "값"])

    def rate_by(col, order):
        t = r1.groupby(col)["2차에도 표시"].agg(건수="count", 재표시="sum").reindex(order).dropna()
        t["재표시율"] = (t["재표시"] / t["건수"]).round(3)
        return t.astype({"건수": int, "재표시": int})

    by_verdict = rate_by("구분", ["정확", "분류수정", "오탐", "오탐(전사)"])
    by_conf = rate_by("LLM_확신도", ["높음", "낮음"])

    only1 = r1[~r1["2차에도 표시"]][["ID", "LLM_오류형태", "LLM_수정형태", "LLM_하위범주", "LLM_확신도", "구분"]]
    only2 = r2.drop(index=list(u2)).merge(sents[["ID", "문장"]], left_on="id", right_on="ID")[
        ["ID", "문장", "error_form", "correction", "subcategory", "confidence", "rationale"]]

    with pd.ExcelWriter("consistency.xlsx") as xw:
        summary.to_excel(xw, sheet_name="요약", index=False)
        by_verdict.to_excel(xw, sheet_name="요약", startrow=len(summary) + 2)
        by_conf.to_excel(xw, sheet_name="요약", startrow=len(summary) + len(by_verdict) + 5)
        only1.to_excel(xw, sheet_name="1차만", index=False)
        only2.to_excel(xw, sheet_name="2차만", index=False)

    print(summary.to_string(index=False))
    print("\n1차 검증 결과별 재표시율\n", by_verdict.to_string())
    print("\n1차 확신도별 재표시율\n", by_conf.to_string())
    print("\n저장: consistency.xlsx")


if __name__ == "__main__":
    main()
