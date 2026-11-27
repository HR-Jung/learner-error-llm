# -*- coding: utf-8 -*-
"""검증 빈칸 채우기: LLM이 표시한 오류 중 '검증'이 빈 줄 → '정확' + LLM 하위범주"""
import sys, warnings
from openpyxl import load_workbook
from openpyxl.worksheet.datavalidation import DataValidation

src, dst = sys.argv[1], sys.argv[2]
with warnings.catch_warnings():
    warnings.simplefilter("ignore")
    wb = load_workbook(src)
ws = wb["태깅"]
H = {c.value: c.column for c in ws[1]}
cell = lambda r, h: ws.cell(row=r, column=H[h])
filled, sub_filled, stripped, special = 0, [], [], []
for r in range(2, ws.max_row + 1):
    if not cell(r, "LLM_하위범주").value:
        continue                                   # LLM이 표시하지 않은 문장은 그대로 둠
    memo = cell(r, "메모").value
    if isinstance(memo, str) and memo.startswith("[자동]"):
        cell(r, "메모").value = memo[len("[자동]"):].strip() or None
        stripped.append(cell(r, "ID").value)
    v = cell(r, "검증").value
    if not v:
        if memo and str(memo).strip().upper().startswith("STT"):
            cell(r, "검증").value = "오탐"          # 메모가 STT로 시작 → 약속한 표기대로 오탐
            special.append((cell(r, "ID").value, cell(r, "LLM_오류형태").value, memo))
        else:
            cell(r, "검증").value = "정확"
            cell(r, "최종_하위범주").value = cell(r, "LLM_하위범주").value
            filled += 1
    elif v == "정확" and not cell(r, "최종_하위범주").value:
        cell(r, "최종_하위범주").value = cell(r, "LLM_하위범주").value
        sub_filled.append(cell(r, "ID").value)

# 드롭다운 다시 달기 (파일을 엑셀에서 저장하면서 형식이 바뀌어 다시 넣어야 함)
ls = wb["목록"]
n1 = len([c.value for c in ls["A"][1:] if c.value]); n2 = len([c.value for c in ls["B"][1:] if c.value])
ws.data_validations.dataValidation = []
for h, col, n in (("검증", "A", n1), ("최종_하위범주", "B", n2)):
    dv = DataValidation(type="list", formula1=f"=목록!${col}$2:${col}${n + 1}", allow_blank=True)
    letter = cell(1, h).column_letter
    dv.add(f"{letter}2:{letter}{ws.max_row + 500}"); ws.add_data_validation(dv)
wb.save(dst)
print("정확으로 채움:", filled); print("최종_하위범주만 채움:", sub_filled)
print("[자동] 지움:", stripped); print("메모가 STT인 빈칸 → 오탐:", special)
print("검증 목록:", [c.value for c in ls["A"][1:] if c.value])
