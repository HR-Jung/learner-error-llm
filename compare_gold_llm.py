# -*- coding: utf-8 -*-
"""
연구자 정답(gold) 태깅과 LLM 사전 태깅 비교 → 정밀도·재현율 계산
-------------------------------------------------------------------
사용법 (코랩):
    !python compare_gold_llm.py gold_text5.xlsx tagging_sheet_llm.xlsx 5

    마지막 숫자는 비교할 텍스트 번호 (정답 태깅을 한 텍스트).

결과: compare_text5.xlsx
    요약        : 정밀도, 재현율, F1, 분류 일치율, Cohen's kappa
    일치        : 연구자와 LLM이 같은 오류를 찾은 경우 (분류 비교 포함)
    LLM만       : LLM만 표시한 오류 → 연구자가 '판정' 열에 정확/오탐 입력
    연구자만    : 연구자만 표시한 오류 (LLM이 놓친 것)

대응 기준: 같은 문장(ID) 안에서 '오류형태'의 단어가 하나라도 겹치면 같은 오류로 봄.
          (연구자는 구 전체를, LLM은 단어 하나만 적은 경우가 있기 때문)
"""

import re
import sys

import pandas as pd

RU_WORD = re.compile(r"[А-Яа-яЁё]+(?:-[А-Яа-яЁё]+)*")
# 겹침 판정에서 제외할 기능어: 이런 단어만 겹친 것은 같은 오류로 보지 않음
STOP = {"и", "в", "на", "с", "к", "о", "по", "для", "что", "не", "а", "но", "из", "за", "от", "у"}


def words(s) -> set:
    """오류형태를 소문자 단어 집합으로 바꿈 (ё는 е로 통일)"""
    return {w.lower().replace("ё", "е") for w in RU_WORD.findall(str(s))}


def overlap(a, b) -> int:
    """두 오류형태가 겹치는 정도. 내용어가 겹치면 그 개수, 기능어만 적힌 경우는 그것끼리 비교"""
    wa, wb = words(a), words(b)
    content = (wa & wb) - STOP
    if content:
        return len(content)
    # 한쪽이 전치사 하나만 적은 경우(예: LLM 'в' ↔ 연구자 'в традиционных рынках')
    if (wa and wa <= STOP and wa & wb) or (wb and wb <= STOP and wa & wb):
        return 1
    return 0


def broad(sub) -> str:
    """하위범주 → 대범주 (격 / 일치 / 기타문법)"""
    head = str(sub).split("-")[0]
    return "기타문법" if head == "기타" else head


def kappa(a: pd.Series, b: pd.Series) -> float:
    """Cohen's kappa: 우연히 일치할 확률을 빼고 계산한 일치도"""
    if len(a) == 0:
        return float("nan")
    po = (a == b).mean()                                   # 실제 일치율
    cats = set(a) | set(b)
    pe = sum((a == c).mean() * (b == c).mean() for c in cats)  # 우연 일치 기대값
    return (po - pe) / (1 - pe) if pe < 1 else 1.0


def main():
    gold_path, llm_path = sys.argv[1], sys.argv[2]
    text_no = int(sys.argv[3]) if len(sys.argv) > 3 else 5

    # ---- 정답 파일 읽기 ----
    g = pd.read_excel(gold_path, sheet_name="태깅")
    g = g[g["텍스트"] == text_no].copy()
    g["sid"] = g["ID"].astype(str).str.replace(r"[a-z]$", "", regex=True)  # 009a → 009
    gold = g[g["오류형태"].notna()].reset_index(drop=True)

    # ---- LLM 파일 읽기 ----
    l = pd.read_excel(llm_path, sheet_name="태깅")
    l = l[l["텍스트"] == text_no].copy()
    llm = l[l["LLM_하위범주"].notna()].reset_index(drop=True)

    # 분모(문장 수, 어절 수)는 문장 기준으로 다시 계산
    sents = l.drop_duplicates("ID")
    n_tokens = int(sents["문장"].map(lambda s: len(RU_WORD.findall(str(s)))).sum())

    # ---- 대응시키기: 같은 문장 안에서 겹침이 큰 쌍부터 1:1로 묶음 ----
    cand = []
    for gi, gr in gold.iterrows():
        for li, lr in llm[llm["ID"] == gr["sid"]].iterrows():
            ov = overlap(gr["오류형태"], lr["LLM_오류형태"])
            if ov > 0:
                cand.append((ov, gi, li))
    cand.sort(reverse=True)
    used_g, used_l, pairs = set(), set(), []
    for ov, gi, li in cand:
        if gi not in used_g and li not in used_l:
            used_g.add(gi); used_l.add(li); pairs.append((gi, li))

    # ---- 세 가지 표 만들기 ----
    both = pd.DataFrame([{
        "ID": gold.at[gi, "sid"], "문장": llm.at[li, "문장"],
        "연구자_오류형태": gold.at[gi, "오류형태"], "LLM_오류형태": llm.at[li, "LLM_오류형태"],
        "연구자_수정형태": gold.at[gi, "수정형태"], "LLM_수정형태": llm.at[li, "LLM_수정형태"],
        "연구자_하위범주": gold.at[gi, "하위범주"], "LLM_하위범주": llm.at[li, "LLM_하위범주"],
        "연구자_표층유형": gold.at[gi, "표층유형"], "LLM_표층유형": llm.at[li, "LLM_표층유형"],
        "연구자_자기수정": gold.at[gi, "자기수정"], "LLM_자기수정": llm.at[li, "LLM_자기수정"],
        "LLM_확신도": llm.at[li, "LLM_확신도"],
    } for gi, li in sorted(pairs)])
    both["대범주_일치"] = both["연구자_하위범주"].map(broad) == both["LLM_하위범주"].map(broad)
    both["하위범주_일치"] = both["연구자_하위범주"] == both["LLM_하위범주"]

    llm_only = llm.drop(index=list(used_l))[
        ["ID", "문장", "LLM_오류형태", "LLM_수정형태", "LLM_하위범주", "LLM_표층유형",
         "LLM_자기수정", "LLM_확신도", "LLM_근거"]].copy()
    llm_only["판정"] = ""        # 연구자가 입력: 정확(실제 오류) / 오탐 / 중복(정답에 있는 오류를 다르게 적은 것)
    llm_only["메모"] = ""

    gold_only = gold.drop(index=list(used_g))[
        ["sid", "문장", "오류형태", "수정형태", "하위범주", "표층유형", "자기수정", "메모"]
    ].rename(columns={"sid": "ID"})

    # ---- 지표 계산 ----
    tp, fp, fn = len(both), len(llm_only), len(gold_only)
    prec, rec = tp / (tp + fp), tp / (tp + fn)
    f1 = 2 * prec * rec / (prec + rec)
    hi = llm["LLM_확신도"] == "높음"
    tp_hi = int((both["LLM_확신도"] == "높음").sum())

    rows = [
        ("텍스트", text_no), ("문장 수", len(sents)), ("어절 수", n_tokens),
        ("연구자 오류 수", len(gold)), ("LLM 오류 수", len(llm)),
        ("일치 (TP)", tp), ("LLM만 (FP 후보)", fp), ("연구자만 (FN)", fn),
        ("정밀도", round(prec, 3)), ("재현율", round(rec, 3)), ("F1", round(f1, 3)),
        ("정밀도 - 확신도 높음", round(tp_hi / hi.sum(), 3) if hi.sum() else None),
        ("정밀도 - 확신도 낮음", round((tp - tp_hi) / (~hi).sum(), 3) if (~hi).sum() else None),
        ("대범주 일치율 (일치 항목)", round(both["대범주_일치"].mean(), 3)),
        ("대범주 kappa", round(kappa(both["연구자_하위범주"].map(broad), both["LLM_하위범주"].map(broad)), 3)),
        ("하위범주 일치율", round(both["하위범주_일치"].mean(), 3)),
        ("하위범주 kappa", round(kappa(both["연구자_하위범주"], both["LLM_하위범주"]), 3)),
        ("표층유형 일치율", round((both["연구자_표층유형"] == both["LLM_표층유형"]).mean(), 3)),
        ("자기수정 일치율", round((both["연구자_자기수정"] == both["LLM_자기수정"]).mean(), 3)),
    ]
    # (가) LLM이 '수정성공'으로 표시한 항목을 빼고 계산 — 연구자가 자기수정 성공을 오류로 세지 않은 경우의 비교용
    ok = llm["LLM_자기수정"] != "수정성공"
    tp_ok = sum(1 for gi, li in pairs if ok[li])
    rows += [
        ("--- 자기수정 성공 제외 ---", ""),
        ("LLM 오류 수 (수정성공 제외)", int(ok.sum())),
        ("정밀도 (수정성공 제외)", round(tp_ok / ok.sum(), 3)),
    ]
    # (나) 핵심 범주(격·일치)만 계산
    g_core = gold["하위범주"].map(broad).isin(["격", "일치"])
    l_core = llm["LLM_하위범주"].map(broad).isin(["격", "일치"])
    rows += [
        ("--- 핵심 범주(격·일치) ---", ""),
        ("연구자 격·일치 오류 수", int(g_core.sum())),
        ("그중 LLM 탐지", sum(1 for gi, li in pairs if g_core[gi])),
        ("재현율 (격·일치)", round(sum(1 for gi, li in pairs if g_core[gi]) / g_core.sum(), 3)),
        ("LLM 격·일치 오류 수", int(l_core.sum())),
        ("그중 연구자와 일치", sum(1 for gi, li in pairs if l_core[li])),
        ("정밀도 (격·일치)", round(sum(1 for gi, li in pairs if l_core[li]) / l_core.sum(), 3)),
    ]
    summary = pd.DataFrame(rows, columns=["항목", "값"])

    # 연구자 대범주별 재현율
    gold["대범주"] = gold["하위범주"].map(broad)
    gold["LLM탐지"] = gold.index.isin(used_g)
    by_cat = gold.groupby("대범주")["LLM탐지"].agg(연구자오류="count", LLM탐지="sum")
    by_cat["재현율"] = (by_cat["LLM탐지"] / by_cat["연구자오류"]).round(3)
    # 학습자별
    gold["학습자"] = gold["sid"].str[0]
    by_learner = gold.groupby("학습자")["LLM탐지"].agg(연구자오류="count", LLM탐지="sum")
    by_learner["LLM오류"] = llm.groupby("학습자").size()

    out = f"compare_text{text_no}.xlsx"
    with pd.ExcelWriter(out) as xw:
        summary.to_excel(xw, sheet_name="요약", index=False)
        by_cat.to_excel(xw, sheet_name="요약", startrow=len(summary) + 2)
        by_learner.to_excel(xw, sheet_name="요약", startrow=len(summary) + len(by_cat) + 5)
        both.to_excel(xw, sheet_name="일치", index=False)
        llm_only.to_excel(xw, sheet_name="LLM만", index=False)
        gold_only.to_excel(xw, sheet_name="연구자만", index=False)

    print(summary.to_string(index=False))
    print("\n", by_cat.to_string())
    print("\n", by_learner.to_string())
    print(f"\n저장: {out}")


if __name__ == "__main__":
    main()
