# -*- coding: utf-8 -*-
"""
판정 반영 지표 계산
------------------------------------------------
입력: 'LLM만' 시트의 '판정' 열을 채운 비교 파일 (compare_gold_llm.py의 결과물)
      판정 값: 정확 / 오탐 / 중복

사용법 (코랩):
    !python adjudicate.py compare_text5_judged.xlsx

판정 처리 방식:
    정확 : 실제 오류인데 연구자 정답에 없던 것 → LLM이 맞게 찾은 오류로 계산,
           기준 오류 수(분모)에도 더함
    오탐 : 오류가 아님 → LLM의 틀린 판정
    중복 : 정답에 있는 오류를 다르게 적은 것
           - 같은 문장의 '연구자만' 항목과 짝이 되면 → 둘 다 찾은 오류로 옮김
           - 짝이 없으면(이미 짝지어진 오류를 한 번 더 센 것) → LLM 오류 수에서 뺌

결과: 화면 출력 + adjudicated_summary.xlsx
"""

import math
import sys

import pandas as pd


def wilson(k: int, n: int, z: float = 1.96):
    """비율 k/n의 95% 신뢰구간 (Wilson 방식: 표본이 작을 때도 안정적)"""
    if n == 0:
        return (float("nan"), float("nan"))
    p = k / n
    center = p + z * z / (2 * n)
    half = z * math.sqrt(p * (1 - p) / n + z * z / (4 * n * n))
    denom = 1 + z * z / n
    return (round((center - half) / denom, 3), round((center + half) / denom, 3))


def prf(tp: int, fp: int, fn: int) -> dict:
    p, r = tp / (tp + fp), tp / (tp + fn)
    return {"일치": tp, "LLM만/오탐": fp, "LLM이 놓침": fn,
            "정밀도": round(p, 3), "정밀도 95%CI": wilson(tp, tp + fp),
            "재현율": round(r, 3), "재현율 95%CI": wilson(tp, tp + fn),
            "F1": round(2 * p * r / (p + r), 3)}


def main():
    path = sys.argv[1]
    both = pd.read_excel(path, sheet_name="일치")
    llm_only = pd.read_excel(path, sheet_name="LLM만")
    gold_only = pd.read_excel(path, sheet_name="연구자만")

    llm_only["판정"] = llm_only["판정"].astype(str).str.strip()
    blank = llm_only[~llm_only["판정"].isin(["정확", "오탐", "중복"])]
    if len(blank):
        print(f"판정이 비었거나 형식이 다른 줄 {len(blank)}개: {blank['ID'].tolist()}")
        sys.exit(1)

    # ---- 1) 판정 전 (연구자 정답을 그대로 기준으로 삼은 값) ----
    raw = prf(len(both), len(llm_only), len(gold_only))

    # ---- 2) '중복' 처리: 같은 문장의 '연구자만' 항목과 짝짓기 ----
    paired_gold = set()     # 짝이 된 '연구자만' 줄 번호
    new_pairs = []          # (LLM 줄, 연구자 줄)
    dropped = []            # 짝 없이 LLM 오류 수에서 빼는 줄
    for li, lr in llm_only[llm_only["판정"] == "중복"].iterrows():
        cands = [gi for gi in gold_only.index[gold_only["ID"] == lr["ID"]] if gi not in paired_gold]
        memo = str(lr.get("메모", ""))
        # 같은 문장에 후보가 여럿이면 메모에 적힌 연구자 오류형태로 고름
        named = [gi for gi in cands if str(gold_only.at[gi, "오류형태"]) in memo]
        pick = named[0] if named else (cands[0] if cands else None)
        if pick is None:
            dropped.append(li)
        else:
            if len(cands) > 1 and not named:
                print(f"주의: {lr['ID']} 문장에 '연구자만' 항목이 여럿 → 첫 항목과 짝지음")
            paired_gold.add(pick); new_pairs.append((li, pick))

    n_correct = int((llm_only["판정"] == "정확").sum())   # 연구자가 놓쳤고 LLM이 찾은 실제 오류
    n_false = int((llm_only["판정"] == "오탐").sum())

    tp = len(both) + len(new_pairs) + n_correct
    fp = n_false
    fn = len(gold_only) - len(paired_gold)
    adj = prf(tp, fp, fn)

    # ---- 3) 연구자 단독 태깅을 같은 기준으로 보면 ----
    n_gold = len(both) + len(gold_only)        # 연구자가 처음 찾은 오류 수
    n_ref = n_gold + n_correct                 # 판정 후 기준 오류 수
    human_recall = round(n_gold / n_ref, 3)

    # ---- 4) 확신도별 정밀도 (판정 반영) ----
    conf_rows = []
    kept = llm_only.drop(index=dropped)
    for level in ("높음", "낮음"):
        ok = int((both["LLM_확신도"] == level).sum()) + int(
            ((kept["LLM_확신도"] == level) & (kept["판정"] != "오탐")).sum())
        bad = int(((kept["LLM_확신도"] == level) & (kept["판정"] == "오탐")).sum())
        conf_rows.append({"확신도": level, "맞음": ok, "오탐": bad,
                          "정밀도": round(ok / (ok + bad), 3) if ok + bad else None})

    # ---- 5) 분류 일치율 (새로 짝지어진 항목 포함) ----
    sub_pairs = list(zip(both["연구자_하위범주"], both["LLM_하위범주"])) + [
        (gold_only.at[gi, "하위범주"], llm_only.at[li, "LLM_하위범주"]) for li, gi in new_pairs]
    sub_agree = sum(a == b for a, b in sub_pairs)

    # ---- 6) LLM만 찾은 실제 오류의 내역 ----
    correct = llm_only[llm_only["판정"] == "정확"]
    n_repair = int((correct["LLM_자기수정"] == "수정성공").sum())

    summary = pd.DataFrame([
        {"구분": "판정 전 (연구자 정답 기준)", **raw},
        {"구분": "판정 반영", **adj},
    ])
    extra = pd.DataFrame([
        ("연구자가 처음 찾은 오류", n_gold),
        ("LLM만 찾은 실제 오류 (판정: 정확)", n_correct),
        ("  그중 자기수정 성공", n_repair),
        ("  그중 그 밖의 오류", n_correct - n_repair),
        ("판정 후 기준 오류 수", n_ref),
        ("연구자 단독 재현율 (판정 후 기준)", human_recall),
        ("LLM 오탐", n_false),
        ("중복 → 짝지어 옮김", len(new_pairs)),
        ("중복 → LLM 오류 수에서 뺌", len(dropped)),
        ("하위범주 일치", f"{sub_agree}/{len(sub_pairs)} = {round(sub_agree / len(sub_pairs), 3)}"),
    ], columns=["항목", "값"])
    conf = pd.DataFrame(conf_rows)

    pd.set_option("display.width", 200)
    print(summary.to_string(index=False))
    print("\n", extra.to_string(index=False))
    print("\n", conf.to_string(index=False))

    with pd.ExcelWriter("adjudicated_summary.xlsx") as xw:
        summary.astype(str).to_excel(xw, sheet_name="지표", index=False)
        extra.to_excel(xw, sheet_name="지표", startrow=5, index=False)
        conf.to_excel(xw, sheet_name="지표", startrow=18, index=False)
        correct.to_excel(xw, sheet_name="LLM만_실제오류", index=False)
        llm_only[llm_only["판정"] == "오탐"].to_excel(xw, sheet_name="LLM_오탐", index=False)
        gold_only.drop(index=list(paired_gold)).to_excel(xw, sheet_name="LLM이_놓침", index=False)
    print("\n저장: adjudicated_summary.xlsx")


if __name__ == "__main__":
    main()
