# -*- coding: utf-8 -*-
"""
최종 분석: 논문용 표 만들기
------------------------------------------------
입력:
    tagging_sheet_llm_verified.xlsx  (LLM 사전 태깅 + 연구자 검증 완료본)
    gold_text5.xlsx                  (연구자 독립 태깅, 텍스트 5)

사용법 (코랩):
    !python final_analysis.py tagging_sheet_llm_verified.xlsx gold_text5.xlsx
    !python final_analysis.py tagging_sheet_llm_verified.xlsx gold_text5.xlsx BDGHI   # 일부 학습자만
    !python final_analysis.py tagging_sheet_llm_verified.xlsx gold_text5.xlsx BDGHI run2_only_verify.xlsx
        # 넷째 값을 주면 오류 분포(시트 7~10)를 1차·2차 실행을 합쳐 계산 (llm_raw_run2 폴더가 같은 곳에 있어야 함)

결과: final_tables.xlsx  (시트별 표)
    1_데이터        학습자별 문장 수·어절 수
    2_정밀도_텍스트 텍스트별 검증 결과와 정밀도
    3_정밀도_확신도 확신도별 정밀도
    4_정밀도_범주   LLM 하위범주별 정밀도와 분류 정확도
    5_재현율_텍스트5 텍스트 5에서의 재현율 (연구자 독립 태깅 기준)
    6_분류수정      LLM 분류와 연구자 최종 분류가 다른 사례
    7_오류분포_하위  하위범주 × 학습자 (검증된 오류)
    8_오류분포_대범주 대범주 × 학습자, 100어절당 빈도
    9_표층_자기수정  표층유형·자기수정 분포
    10_텍스트5_전체  텍스트 5의 전체 오류(LLM이 놓친 것 포함) 분포
    11_오탐목록, 12_LLM이놓친오류  사례 분석용 목록

검증 값 처리:
    정확·분류수정 → 실제 오류 (최종_하위범주 사용)
    오탐          → 오류 아님. 메모가 'STT' 또는 '전사 오류'로 시작하면 전사 문제로 따로 분류
    중복          → 같은 오류를 두 번 센 것. 모든 계산에서 제외
"""

import json
import math
import re
import sys
from pathlib import Path

import pandas as pd

RU_WORD = re.compile(r"[А-Яа-яЁё]+(?:-[А-Яа-яЁё]+)*")
STOP = {"и", "в", "на", "с", "к", "о", "по", "для", "что", "не", "а", "но", "из", "за", "от", "у"}
SUB_ORDER = ["격-동사지배", "격-전치사지배", "격-형용사·명사지배", "격-수량표현", "격-부정생격", "격-기타",
             "일치-성", "일치-수", "일치-격", "일치-주어술어",
             "기타-상", "기타-시제", "기타-전치사선택", "기타-어순", "기타-그외"]
BROAD_ORDER = ["격", "일치", "기타문법"]


def broad(sub) -> str:
    head = str(sub).split("-")[0]
    return "기타문법" if head == "기타" else head


def wilson(k, n, z=1.96) -> str:
    """비율 k/n의 95% 신뢰구간을 '0.90~0.96' 형태의 글자로 돌려줌"""
    if n == 0:
        return ""
    p = k / n
    c = p + z * z / (2 * n)
    h = z * math.sqrt(p * (1 - p) / n + z * z / (4 * n * n))
    d = 1 + z * z / n
    return f"{(c - h) / d:.3f}~{(c + h) / d:.3f}"


def words(s) -> set:
    return {w.lower().replace("ё", "е") for w in RU_WORD.findall(str(s))}


def overlap(a, b) -> int:
    wa, wb = words(a), words(b)
    content = (wa & wb) - STOP
    if content:
        return len(content)
    if (wa and wa <= STOP and wa & wb) or (wb and wb <= STOP and wa & wb):
        return 1
    return 0


def precision_table(e: pd.DataFrame, by: str, order=None) -> pd.DataFrame:
    """e: LLM이 표시한 줄(구분 열 포함). by 열 기준으로 검증 결과와 정밀도를 계산"""
    t = pd.crosstab(e[by], e["구분"]).reindex(
        columns=["정확", "분류수정", "오탐", "오탐(전사)", "중복"], fill_value=0)
    if order:
        t = t.reindex([o for o in order if o in t.index])
    t.loc["합계"] = t.sum()
    t.insert(0, "LLM 표시", t.sum(axis=1))
    true = t["정확"] + t["분류수정"]
    n = true + t["오탐"]                       # 전사 문제와 중복은 분모에서 제외
    t["실제 오류"] = true
    t["정밀도"] = (true / n).round(3)
    t["95% 신뢰구간"] = [wilson(k, m) for k, m in zip(true, n)]
    t["정밀도(전사 포함)"] = (true / (n + t["오탐(전사)"])).round(3)   # 전사 문제도 틀린 것으로 셀 때
    return t


def main():
    ver_path, gold_path = sys.argv[1], sys.argv[2]
    # 셋째 값(선택): 분석에 넣을 학습자 기호. 예) BDGHI → E를 뺀 5명만 / E → E만
    learners = list(sys.argv[3]) if len(sys.argv) > 3 else None
    # 넷째 값(선택): 2차에만 표시된 항목의 검증 파일. 주면 오류 분포(시트 7~10)를 두 실행을 합쳐서 계산
    run2_path = sys.argv[4] if len(sys.argv) > 4 else None
    out_name = f"final_tables_{sys.argv[3]}.xlsx" if learners else "final_tables.xlsx"
    if run2_path:
        out_name = out_name.replace(".xlsx", "_2runs.xlsx")
    L = pd.read_excel(ver_path, sheet_name="태깅")
    if learners:
        L = L[L["학습자"].isin(learners)].copy()
    for c in ("검증", "최종_하위범주", "메모"):
        L[c] = L[c].astype("string").str.strip()

    # ---------- 1. 데이터 규모 ----------
    sents = L.drop_duplicates("ID").copy()
    sents["어절"] = sents["문장"].map(lambda s: len(RU_WORD.findall(str(s))))
    data = sents.groupby("학습자").agg(문장수=("ID", "count"), 어절수=("어절", "sum"))
    data.loc["합계"] = data.sum()
    tokens = data["어절수"]

    # ---------- LLM 표시 줄 분류 ----------
    e = L[L["LLM_하위범주"].notna()].copy()
    if e["검증"].isna().any():
        print("검증이 빈 줄이 있습니다:", e.loc[e["검증"].isna(), "ID"].tolist()); sys.exit(1)
    stt = e["메모"].fillna("").str.upper().str.replace(" ", "").str.startswith(("STT", "전사오류"))
    e["구분"] = e["검증"]
    e.loc[(e["검증"] == "오탐") & stt, "구분"] = "오탐(전사)"
    true = e[e["검증"].isin(["정확", "분류수정"])].copy()     # 검증된 실제 오류
    true["대범주"] = true["최종_하위범주"].map(broad)
    true["출처"] = "1차 표시"

    # ---------- 2차에만 표시된 실제 오류 (있으면 분포 계산에 더함) ----------
    dist = true                                   # 시트 7~9에 쓸 자료
    extra2 = None
    if run2_path:
        r2 = pd.read_excel(run2_path, sheet_name="2차만")
        r2 = r2[r2["판정"].isin(["정확", "분류수정"])].copy()
        r2["학습자"] = r2["ID"].str[0]
        r2["텍스트"] = r2["ID"].str.split("-").str[2].astype(int)
        if learners:
            r2 = r2[r2["학습자"].isin(learners)]
        r2["최종_하위범주"] = r2["최종_하위범주"].fillna(r2["LLM_하위범주"])
        # 표층유형·자기수정은 2차 응답 원본(llm_raw_run2 폴더)에서 가져옴. 폴더가 없으면 '미확인'
        raw = {}
        for p in Path("llm_raw_run2").glob("*.json"):
            for x in json.loads(p.read_text(encoding="utf-8"))["errors"]:
                raw.setdefault((x["id"], x["error_form"], x["subcategory"]), x)
        key = list(zip(r2["ID"], r2["LLM_오류형태"], r2["LLM_하위범주"]))
        r2["LLM_표층유형"] = [raw[k]["surface"] if k in raw else "미확인" for k in key]
        r2["LLM_자기수정"] = [raw[k]["self_repair"] if k in raw else "미확인" for k in key]
        r2["대범주"] = r2["최종_하위범주"].map(broad)
        r2["출처"] = "2차에만 표시"
        r2["메모"] = r2["메모"].astype("string")
        extra2 = r2
        dist = pd.concat([true, r2], ignore_index=True)
        n_unknown = int((r2["LLM_표층유형"] == "미확인").sum())
        if n_unknown:
            print(f"알림: llm_raw_run2 폴더가 없어 2차 항목 {n_unknown}건의 표층유형·자기수정을 '미확인'으로 둡니다.")

    # ---------- 2~4. 정밀도 ----------
    p_text = precision_table(e, "텍스트")
    p_conf = precision_table(e, "LLM_확신도", ["높음", "낮음"])
    p_cat = precision_table(e, "LLM_하위범주", SUB_ORDER)
    p_cat["분류 정확도"] = (p_cat["정확"] / p_cat["실제 오류"]).round(3)   # 실제 오류 중 분류까지 맞은 비율

    # ---------- 5. 텍스트 5 재현율 ----------
    g = pd.read_excel(gold_path, sheet_name="태깅")
    g = g[(g["텍스트"] == 5) & g["오류형태"].notna()].copy()
    if learners:
        g = g[g["학습자"].isin(learners)].copy()
    g["sid"] = g["ID"].astype(str).str.replace(r"[a-z]$", "", regex=True)
    g = g.reset_index(drop=True)
    t5 = true[true["텍스트"] == 5]
    cand = []
    for gi, gr in g.iterrows():
        for li, lr in t5[t5["ID"] == gr["sid"]].iterrows():
            ov = overlap(gr["오류형태"], lr["LLM_오류형태"])
            # 오류형태가 겹치지 않아도, 검증 메모에 연구자 오류형태가 적혀 있으면 같은 오류로 봄(진단 오류 사례)
            if ov == 0 and str(gr["오류형태"]) in ("" if pd.isna(lr["메모"]) else str(lr["메모"])):
                ov = 1
            if ov:
                cand.append((ov, gi, li))
    cand.sort(reverse=True)
    ug, ul = set(), set()
    for ov, gi, li in cand:
        if gi not in ug and li not in ul:
            ug.add(gi); ul.add(li)
    g["LLM탐지"] = g.index.isin(ug)
    g["대범주"] = g["하위범주"].map(broad)
    missed = g[~g["LLM탐지"]]
    llm_extra = t5.drop(index=list(ul))            # LLM만 찾은 실제 오류
    n_ref = len(t5) + len(missed)                  # 텍스트 5의 기준 오류 수
    rec_rows = [
        ("연구자 독립 태깅 오류 수", len(g), ""),
        ("  그중 LLM도 찾음", int(g["LLM탐지"].sum()), ""),
        ("  그중 LLM이 놓침", len(missed), ""),
        ("재현율 (연구자 태깅 기준)", round(g["LLM탐지"].mean(), 3), wilson(int(g["LLM탐지"].sum()), len(g))),
        ("LLM만 찾은 실제 오류", len(llm_extra), ""),
        ("  그중 자기수정 성공", int((llm_extra["LLM_자기수정"] == "수정성공").sum()), ""),
        ("기준 오류 수 (연구자 + LLM만 찾은 것)", n_ref, ""),
        ("LLM 재현율 (판정 반영)", round(len(t5) / n_ref, 3), wilson(len(t5), n_ref)),
        ("연구자 단독 재현율 (판정 반영)", round(len(g) / n_ref, 3), wilson(len(g), n_ref)),
    ]
    recall = pd.DataFrame(rec_rows, columns=["항목", "값", "95% 신뢰구간"])
    rec_cat = g.groupby("대범주")["LLM탐지"].agg(연구자오류="count", LLM탐지="sum").reindex(BROAD_ORDER)
    rec_cat["재현율"] = (rec_cat["LLM탐지"] / rec_cat["연구자오류"]).round(3)

    # ---------- 6. 분류수정 사례 ----------
    fix = e[e["검증"] == "분류수정"][["ID", "LLM_오류형태", "LLM_수정형태", "LLM_하위범주",
                                    "최종_하위범주", "LLM_확신도", "메모"]]
    fix_pairs = fix.groupby(["LLM_하위범주", "최종_하위범주"]).size().rename("건수").reset_index()

    # ---------- 7~9. 오류 분포 (검증된 오류, 텍스트 2~8) ----------
    dist_sub = pd.crosstab(dist["최종_하위범주"], dist["학습자"]).reindex(SUB_ORDER).dropna(how="all").fillna(0).astype(int)
    dist_sub["합계"] = dist_sub.sum(axis=1)
    dist_sub["비율(%)"] = (dist_sub["합계"] / dist_sub["합계"].sum() * 100).round(1)
    dist_sub.loc["합계"] = dist_sub.sum()
    dist_sub.loc["합계", "비율(%)"] = 100.0
    int_cols = [c for c in dist_sub.columns if c != "비율(%)"]
    dist_sub[int_cols] = dist_sub[int_cols].astype(int)      # 12.0 → 12

    dist_b = pd.crosstab(dist["대범주"], dist["학습자"]).reindex(BROAD_ORDER)
    dist_b["합계"] = dist_b.sum(axis=1)
    dist_b.loc["전체 오류"] = dist_b.sum()
    rate = (dist_b / tokens.reindex(dist_b.columns).values * 100).round(2)   # 100어절당 빈도
    rate.index = [f"{i} (100어절당)" for i in rate.index]
    dist_broad = pd.concat([dist_b, rate])
    dist_broad.loc["어절수"] = tokens.reindex(dist_broad.columns).values

    surf = pd.crosstab(dist["대범주"], dist["LLM_표층유형"]).reindex(BROAD_ORDER)
    surf.loc["합계"] = surf.sum()
    rep = pd.crosstab(e["LLM_자기수정"], e["구분"])
    rep_true = pd.crosstab(dist["대범주"], dist["LLM_자기수정"]).reindex(BROAD_ORDER)
    rep_true.loc["합계"] = rep_true.sum()

    # ---------- 10. 텍스트 5 전체 오류 ----------
    missed5 = missed.copy()
    parts = [t5[["학습자", "최종_하위범주"]].rename(columns={"최종_하위범주": "하위범주"}).assign(출처="1차 표시")]
    if extra2 is not None:
        e5 = extra2[extra2["텍스트"] == 5]
        # 2차가 새로 찾은 것이 '연구자만' 목록에 있던 오류라면 그 목록에서 뺌
        found = {gi for gi, gr in missed5.iterrows() for _, lr in e5.iterrows()
                 if gr["sid"] == lr["ID"] and overlap(gr["오류형태"], lr["LLM_오류형태"])}
        missed5 = missed5.drop(index=list(found))
        parts.append(e5[["학습자", "최종_하위범주"]].rename(columns={"최종_하위범주": "하위범주"}).assign(출처="2차에만 표시"))
    parts.append(missed5.assign(학습자=missed5["sid"].str[0])[["학습자", "하위범주"]].assign(출처="연구자만"))
    full5 = pd.concat(parts, ignore_index=True)
    src_cols = [c for c in ("1차 표시", "2차에만 표시", "연구자만") if c in set(full5["출처"])]
    full5_tab = pd.crosstab(full5["하위범주"], full5["출처"]).reindex(SUB_ORDER).dropna(how="all").fillna(0).astype(int)
    full5_tab = full5_tab.reindex(columns=src_cols, fill_value=0)
    full5_tab["합계"] = full5_tab.sum(axis=1)
    full5_tab.loc["합계"] = full5_tab.sum()
    llm_cols = [c for c in src_cols if c != "연구자만"]
    full5_tab["LLM 탐지율"] = (full5_tab[llm_cols].sum(axis=1) / full5_tab["합계"]).round(2)

    # ---------- 11~12. 사례 목록 ----------
    fp_list = e[e["검증"] == "오탐"][["ID", "문장", "LLM_오류형태", "LLM_수정형태", "LLM_하위범주",
                                    "LLM_확신도", "LLM_근거", "구분", "메모"]]
    miss_list = missed[["sid", "문장", "오류형태", "수정형태", "하위범주", "표층유형", "메모"]].rename(columns={"sid": "ID"})

    basis = "1차와 2차 실행을 합친 실제 오류" if run2_path else "1차 실행의 실제 오류"
    guide = pd.DataFrame([
        ("분석 대상 학습자", ", ".join(learners) if learners else "전체"),
        ("시트 2~6 (LLM 성능)", "1차 실행 기준"),
        ("시트 7~9 (오류 분포)", f"{basis} {len(dist)}건"),
        ("시트 10 (텍스트 5 전체)", "LLM 표시 중 실제 오류 + 연구자만 찾은 오류"),
        ("시트 11~12 (사례 목록)", "1차 실행 기준"),
        ("주의", "시트 7~9는 LLM이 찾은 오류만 센 것이므로 실제 오류 수의 최소 추정치임"),
    ], columns=["항목", "내용"])
    with pd.ExcelWriter(out_name) as xw:
        guide.to_excel(xw, sheet_name="0_안내", index=False)
        data.to_excel(xw, sheet_name="1_데이터")
        p_text.to_excel(xw, sheet_name="2_정밀도_텍스트")
        p_conf.to_excel(xw, sheet_name="3_정밀도_확신도")
        p_cat.to_excel(xw, sheet_name="4_정밀도_범주")
        recall.to_excel(xw, sheet_name="5_재현율_텍스트5", index=False)
        rec_cat.to_excel(xw, sheet_name="5_재현율_텍스트5", startrow=len(recall) + 2)
        fix.to_excel(xw, sheet_name="6_분류수정", index=False)
        fix_pairs.to_excel(xw, sheet_name="6_분류수정", startrow=len(fix) + 2, index=False)
        dist_sub.to_excel(xw, sheet_name="7_오류분포_하위")
        dist_broad.to_excel(xw, sheet_name="8_오류분포_대범주")
        surf.to_excel(xw, sheet_name="9_표층_자기수정")
        rep_true.to_excel(xw, sheet_name="9_표층_자기수정", startrow=len(surf) + 3)
        rep.to_excel(xw, sheet_name="9_표층_자기수정", startrow=len(surf) + len(rep_true) + 6)
        full5_tab.to_excel(xw, sheet_name="10_텍스트5_전체")
        fp_list.to_excel(xw, sheet_name="11_오탐목록", index=False)
        miss_list.to_excel(xw, sheet_name="12_LLM이놓친오류", index=False)

    pd.set_option("display.width", 250)
    for title, t in [("1. 데이터", data), ("2. 텍스트별 정밀도", p_text), ("3. 확신도별", p_conf),
                     ("4. LLM 하위범주별", p_cat), ("5. 텍스트 5 재현율", recall), ("", rec_cat),
                     ("6. 분류수정", fix_pairs), ("7. 하위범주 × 학습자", dist_sub),
                     ("8. 대범주 × 학습자", dist_broad), ("9. 표층유형", surf), ("자기수정(실제 오류)", rep_true),
                     ("자기수정 × 검증", rep), ("10. 텍스트 5 전체", full5_tab)]:
        print(f"\n=== {title} ===" if title else "")
        print(t.to_string())
    print(f"\n저장: {out_name}")


if __name__ == "__main__":
    main()
