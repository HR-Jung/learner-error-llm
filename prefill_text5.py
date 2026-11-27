# -*- coding: utf-8 -*-
"""텍스트 5의 '검증' 열을 정답 비교·판정 결과로 미리 채움 (이미 입력된 칸은 건드리지 않음)"""
import sys, warnings
from collections import defaultdict, deque
import pandas as pd
from openpyxl import load_workbook
from openpyxl.worksheet.datavalidation import DataValidation

llm_path, judged_path, out_path = sys.argv[1], sys.argv[2], sys.argv[3]
both = pd.read_excel(judged_path, sheet_name="일치")
lonly = pd.read_excel(judged_path, sheet_name="LLM만")
gonly = pd.read_excel(judged_path, sheet_name="연구자만")

queue = defaultdict(deque)   # (ID, LLM 오류형태, LLM 하위범주) → 넣을 값들
for r in both.itertuples():
    if r.연구자_하위범주 == r.LLM_하위범주:
        v = ("정확", r.LLM_하위범주, "[자동]")
    else:
        v = ("분류수정", r.연구자_하위범주, f"[자동] 연구자 수정: {r.연구자_오류형태} → {r.연구자_수정형태}")
    queue[(r.ID, r.LLM_오류형태, r.LLM_하위범주)].append(v)
used_gold = set()
for r in lonly.itertuples():
    key = (r.ID, r.LLM_오류형태, r.LLM_하위범주)
    if r.판정 == "정확":
        v = ("정확", r.LLM_하위범주, "[자동] 정답에 없던 오류")
    elif r.판정 == "오탐":
        v = ("오탐", None, "[자동]")
    else:  # 중복
        cand = [i for i in gonly.index[gonly["ID"] == r.ID] if i not in used_gold]
        if cand:
            g = gonly.loc[cand[0]]; used_gold.add(cand[0])
            v = ("분류수정", g["하위범주"], f"[자동] 진단 오류. 연구자 수정: {g['오류형태']} → {g['수정형태']}")
        else:
            v = ("중복", None, "[자동] 같은 오류를 두 번 셈")
    queue[key].append(v)

with warnings.catch_warnings():
    warnings.simplefilter("ignore")
    wb = load_workbook(llm_path)
ws = wb["태깅"]
H = {c.value: c.column for c in ws[1]}
filled = kept = 0; diffs = []
for row in range(2, ws.max_row + 1):
    get = lambda h: ws.cell(row=row, column=H[h]).value
    if get("텍스트") != 5 or not get("LLM_하위범주"):
        continue
    key = (get("ID"), get("LLM_오류형태"), get("LLM_하위범주"))
    if not queue[key]:
        print("짝 없음:", key); continue
    v = queue[key].popleft()
    if get("검증"):                       # 연구자가 이미 입력한 칸은 그대로 둠
        kept += 1
        if (get("검증"), get("최종_하위범주")) != (v[0], v[1]):
            diffs.append((key[0], key[1], get("검증"), get("최종_하위범주"), v[0], v[1]))
        continue
    ws.cell(row=row, column=H["검증"]).value = v[0]
    ws.cell(row=row, column=H["최종_하위범주"]).value = v[1]
    ws.cell(row=row, column=H["메모"]).value = v[2]
    filled += 1

# 드롭다운 다시 달기 ('중복' 추가)
ls = wb["목록"]
opts = [c.value for c in ls["A"][1:] if c.value]
if "중복" not in opts:
    ls.cell(row=len(opts) + 2, column=1).value = "중복"; opts.append("중복")
nsub = len([c.value for c in ls["B"][1:] if c.value])
ws.data_validations.dataValidation = []
for h, col, n in (("검증", "A", len(opts)), ("최종_하위범주", "B", nsub)):
    dv = DataValidation(type="list", formula1=f"=목록!${col}$2:${col}${n + 1}", allow_blank=True)
    letter = ws.cell(row=1, column=H[h]).column_letter
    dv.add(f"{letter}2:{letter}{ws.max_row + 500}"); ws.add_data_validation(dv)
wb.save(out_path)
print("채움", filled, "/ 기존 입력 유지", kept)
for d in diffs: print("기존 입력과 다름:", d)
print("남은 큐:", {k: list(v) for k, v in queue.items() if v})
