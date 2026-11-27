# -*- coding: utf-8 -*-
"""
LLM(Claude) 사전 태깅 스크립트
------------------------------------------------
입력 : tagging_sheet.xlsx  (make_tagging_sheet.py로 만든 양식, 태그 입력 전 상태)
출력 : tagging_sheet_llm.xlsx  (LLM 태그 + 연구자 검증용 열)
       llm_raw/  폴더       (텍스트별 LLM 원본 응답 JSON — 재실행 시 건너뜀)
       run_log.json         (모델명·실행일시·프롬프트 — 논문 부록용)

코랩 준비:
    1) 왼쪽 열쇠 아이콘(보안 비밀)에 이름 ANTHROPIC_API_KEY 로 API 키 저장
       → '노트북 액세스' 켜기
    2) !pip install -q -U anthropic      (-U: 최신 버전으로 설치)
    3) !python llm_pretag.py

처리 단위: 파일 1개(학습자 1명 × 텍스트 1개, 약 25~30문장)를 한 번에 보냄
          → 42회 요청. 앞뒤 문맥을 함께 보기 때문에 판정이 더 정확함.
"""

import json
import os
import sys
import time
from datetime import datetime, timezone
from pathlib import Path

import pandas as pd

# ===============================================================
# 1. 설정 — 필요하면 여기만 바꾸세요
# ===============================================================
MODEL = "claude-sonnet-5-5"      # 사용할 모델 (논문에 이 이름 그대로 기재)
INPUT_XLSX = "tagging_sheet_input.xlsx"   # gold_text5.xlsx와 문장이 동일한 입력 파일
OUTPUT_XLSX = "tagging_sheet_llm.xlsx"
RAW_DIR = Path("llm_raw")        # 응답 원본 저장 폴더
MAX_TOKENS = 16000               # 응답 최대 길이 (모델의 사고 과정 포함)

# 태그 목록: make_tagging_sheet.py와 반드시 같아야 함
SUBCATS = [
    "격-동사지배", "격-전치사지배", "격-형용사·명사지배", "격-수량표현",
    "격-부정생격", "격-기타",
    "일치-성", "일치-수", "일치-격", "일치-주어술어",
    "기타-상", "기타-시제", "기타-전치사선택", "기타-어순", "기타-그외",
]
SURFACE = ["생략", "첨가", "오형성", "어순"]
REPAIR = ["없음", "수정성공", "수정실패"]
CONFIDENCE = ["높음", "낮음"]

# ===============================================================
# 2. 프롬프트 — 논문 부록에 이 텍스트를 그대로 싣습니다
# ===============================================================
SYSTEM_PROMPT = """당신은 러시아어 문법 전문가이자 학습자 코퍼스 주석자입니다.
입력은 한국인 러시아어 학습자가 한국어 원문을 러시아어로 순차 통역한 발화를 STT로 전사한 텍스트입니다.
각 줄은 "문장ID<TAB>문장" 형식입니다.

[과제]
러시아어 문장 자체의 '문법 오류'만 찾아 주석하십시오.
원문과의 의미 대응(통역 정확성), 어휘 선택의 자연스러움, 문체, 구두점은 판정하지 마십시오.

[주석 범위]
- 핵심 범주: 격 오류, 일치 오류 (아래 하위범주 중 '격-', '일치-'로 시작하는 것)
- 그 밖의 문법 오류(상, 시제, 전치사 선택, 어순 등)는 '기타-' 하위범주로 표시하십시오.
- 어휘 오류(단어 자체를 잘못 고른 경우)는 주석하지 마십시오.

[구어 처리 원칙]
- 반복, 머뭇거림(э-э, ну 등), 말 끊김 자체는 오류가 아닙니다.
- 학습자가 틀린 형태를 말한 뒤 스스로 고친 경우: 틀린 형태를 오류로 기록하고 self_repair를 '수정성공'으로 하십시오.
  예) "о проблема... о проблеме" → error_form "проблема", correction "проблеме", self_repair "수정성공"
- 고치려 했으나 여전히 틀린 경우 '수정실패', 고치려는 시도가 없으면 '없음'.
- 문장이 중간에 끊긴 경우, 실제로 발화된 부분에 대해서만 판정하십시오.
- [?단어]처럼 대괄호와 물음표로 표시된 부분은 연구자가 음성을 확인했으나 판별할 수 없었던 부분입니다.
  이 부분은 오류로 판정하지 마십시오.
- 문장 경계는 STT가 자동으로 나눈 것이라 실제 발화와 다를 수 있습니다. 한 문장이 두 줄로 나뉘어
  보이면(예: 앞 줄이 술어 없이 끝나고 다음 줄이 "Но и ..."로 시작) 두 줄을 이어서 하나의 문장으로 판정하십시오.
  문장이 나뉜 것 자체와 대문자·구두점은 오류가 아닙니다. 오류는 틀린 어형이 실제로 있는 줄의 ID로 기록하십시오.
- 러시아어 원어민이 문법적으로 허용하는 변이형은 오류가 아닙니다. 확실하지 않으면 confidence를 '낮음'으로 하십시오.

[하위범주 정의]
격-동사지배: 동사가 요구하는 격과 다름 (*помогать друга → другу)
격-전치사지배: 전치사가 요구하는 격과 다름 (*с друг → с другом)
격-형용사·명사지배: 형용사·명사가 요구하는 격과 다름 (*полный вода → воды)
격-수량표현: 수사·수량어 뒤 격·수 오류 (*пять студенты → студентов)
격-부정생격: 부정 구문의 생격 오류 (*нет проблема → проблемы)
격-기타: 위에 속하지 않는 격 오류
일치-성 / 일치-수 / 일치-격: 수식어(형용사·대명사·형동사)와 명사 사이 불일치 (*новый страна → новая)
일치-주어술어: 주어와 술어 동사의 성·수·인칭 불일치 (*Россия заявил → заявила)
기타-상 / 기타-시제 / 기타-전치사선택 / 기타-어순 / 기타-그외

[표층유형]
생략: 필요한 요소가 빠짐 / 첨가: 불필요한 요소 / 오형성: 잘못된 형태 선택 / 어순: 순서 오류

[출력 규칙]
- 오류 하나당 항목 하나. 한 문장에 오류가 여러 개면 여러 항목.
- error_form: 문장에 나온 그대로의 틀린 어형. 고쳐야 하는 최소 범위만 적으십시오.
- correction: error_form과 같은 범위를 고친 형태. 고칠 방법이 여러 가지면 학습자 발화에서 가장 적게 바꾸는 쪽을 택하십시오.
- 일치 오류: 기준이 되는 말(명사·주어)이 아니라, 거기에 맞춰야 하는 말(수식어·술어)을 적으십시오.
  예) *новый страна → error_form "новый", correction "новая" / *Россия заявил → "заявил", "заявила"
- 격 지배 오류에서 명사구 전체의 격이 틀렸으면 명사구 전체를 적으십시오.
  예) *помогать новый друг → "новый друг", "новому другу"
- 생략: 빠진 요소 바로 옆 단어를 함께 적으십시오. 예) *живу Москве → "Москве", "в Москве"
- 첨가: 불필요한 요소를 포함해 적고 correction에서 빼십시오. 예) *позвонил к другу → "к другу", "другу"
- 자기수정: 처음에 말한 틀린 형태를 error_form에 적으십시오.
- 연쇄 수정: 한 오류를 고치는 과정에서 다른 곳도 함께 바꿔야 할 때는 오류 하나로만 기록하십시오.
  예) *не только в рынках, но и магазинах → error_form "в", correction "на"
      (на로 고치면 магазинах 앞에 в가 필요해지지만, 이는 별도 오류로 세지 않음)
- 장소 표현의 в/на 혼동은 격이 아니라 '기타-전치사선택', 표층유형 '오형성'입니다.
- 오류가 없는 문장은 출력하지 마십시오.
- rationale: 판정 근거를 한국어로 한 문장.
"""

# 응답 형식(JSON 스키마): 모델이 이 구조로만 답하도록 강제합니다.
SCHEMA = {
    "type": "object",
    "properties": {
        "errors": {
            "type": "array",
            "items": {
                "type": "object",
                "properties": {
                    "id": {"type": "string"},
                    "error_form": {"type": "string"},
                    "correction": {"type": "string"},
                    "subcategory": {"type": "string", "enum": SUBCATS},
                    "surface": {"type": "string", "enum": SURFACE},
                    "self_repair": {"type": "string", "enum": REPAIR},
                    "confidence": {"type": "string", "enum": CONFIDENCE},
                    "rationale": {"type": "string"},
                },
                "required": ["id", "error_form", "correction", "subcategory",
                             "surface", "self_repair", "confidence", "rationale"],
                "additionalProperties": False,
            },
        }
    },
    "required": ["errors"],
    "additionalProperties": False,
}


# ===============================================================
# 3. API 호출
# ===============================================================
def get_client():
    """코랩 보안 비밀 또는 환경변수에서 API 키를 읽어 클라이언트를 만듭니다."""
    import anthropic
    key = os.environ.get("ANTHROPIC_API_KEY")
    if not key:
        try:
            from google.colab import userdata      # 코랩 '보안 비밀'
            key = userdata.get("ANTHROPIC_API_KEY")
        except Exception:
            pass
    if not key:
        sys.exit("API 키가 없습니다. 코랩 보안 비밀에 ANTHROPIC_API_KEY를 저장하세요.")
    # max_retries: 일시적 오류(과부하 등) 시 자동으로 다시 시도하는 횟수
    return anthropic.Anthropic(api_key=key, max_retries=5)


def tag_one_file(client, file_key: str, sents: pd.DataFrame) -> dict:
    """파일 하나(문장 여러 개)를 보내고 오류 목록(JSON)을 받아 옵니다."""
    lines = "\n".join(f"{r.ID}\t{r.문장}" for r in sents.itertuples())
    resp = client.messages.create(
        model=MODEL,
        max_tokens=MAX_TOKENS,
        # 시스템 프롬프트는 42번 모두 같으므로 캐시해서 비용을 줄입니다.
        system=[{"type": "text", "text": SYSTEM_PROMPT,
                 "cache_control": {"type": "ephemeral"}}],
        messages=[{"role": "user", "content": f"[파일 {file_key}]\n{lines}"}],
        # 구조화된 출력: SCHEMA에 맞는 JSON만 돌려받음
        output_config={"format": {"type": "json_schema", "schema": SCHEMA}},
        # ※ 이 모델은 temperature 등을 지정하면 오류가 나므로 넣지 않습니다.
    )
    # 응답에는 사고(thinking) 블록과 텍스트 블록이 섞여 있을 수 있음 → 텍스트만 사용
    text = "".join(b.text for b in resp.content if b.type == "text")
    result = json.loads(text)
    result["_usage"] = {"input": resp.usage.input_tokens,
                        "output": resp.usage.output_tokens}
    return result


# ===============================================================
# 4. 결과를 엑셀 양식으로 합치기
# ===============================================================
LLM_COLS = ["LLM_오류형태", "LLM_수정형태", "LLM_범주", "LLM_하위범주",
            "LLM_표층유형", "LLM_자기수정", "LLM_확신도", "LLM_근거"]
CHECK_COLS = ["검증", "최종_하위범주", "메모"]
CHECK_OPTIONS = ["정확", "오탐", "분류수정"]


def merge(base: pd.DataFrame, raw_by_file: dict) -> pd.DataFrame:
    """문장 표에 LLM 오류를 붙입니다. 오류가 2개인 문장은 2줄이 됩니다."""
    errs = {}
    for res in raw_by_file.values():
        for e in res["errors"]:
            errs.setdefault(e["id"], []).append(e)

    out = []
    keep = ["ID", "학습자", "텍스트", "문장번호", "문장", "어절수"]
    for r in base[keep].to_dict("records"):
        found = errs.get(r["ID"], [])
        if not found:
            out.append({**r, **{c: "" for c in LLM_COLS + CHECK_COLS}})
        for k, e in enumerate(found):
            row = dict(r)
            if k > 0:
                row["어절수"] = 0   # 같은 문장의 두 번째 줄부터는 어절 수 중복 집계 방지
            row.update({
                "LLM_오류형태": e["error_form"], "LLM_수정형태": e["correction"],
                "LLM_범주": e["subcategory"].split("-")[0].replace("기타", "기타문법"),
                "LLM_하위범주": e["subcategory"], "LLM_표층유형": e["surface"],
                "LLM_자기수정": e["self_repair"], "LLM_확신도": e["confidence"],
                "LLM_근거": e["rationale"],
                "검증": "", "최종_하위범주": "", "메모": "",
            })
            out.append(row)

    unknown = set(errs) - set(base["ID"])   # 모델이 없는 ID를 지어낸 경우 확인
    if unknown:
        print(f"경고: 표에 없는 ID {len(unknown)}개 → 무시함: {sorted(unknown)[:5]}")
    return pd.DataFrame(out)


def save_excel(df: pd.DataFrame, path: str):
    from openpyxl import load_workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.worksheet.datavalidation import DataValidation

    lists = pd.DataFrame({"검증": pd.Series(CHECK_OPTIONS), "하위범주": pd.Series(SUBCATS)})
    with pd.ExcelWriter(path) as xw:
        df.to_excel(xw, sheet_name="태깅", index=False)
        lists.to_excel(xw, sheet_name="목록", index=False)

    wb = load_workbook(path)
    ws = wb["태깅"]
    wb["목록"].sheet_state = "hidden"
    headers = [c.value for c in ws[1]]
    n = ws.max_row + 500
    for col, src in (("검증", "A"), ("최종_하위범주", "B")):
        k = len(lists[col if col == "검증" else "하위범주"].dropna())
        dv = DataValidation(type="list", formula1=f"=목록!${src}$2:${src}${k + 1}", allow_blank=True)
        letter = ws.cell(row=1, column=headers.index(col) + 1).column_letter
        dv.add(f"{letter}2:{letter}{n}")
        ws.add_data_validation(dv)

    width = {"문장": 70, "LLM_근거": 45, "메모": 25}
    for j, h in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=j)
        ws.column_dimensions[cell.column_letter].width = width.get(h, 13)
        cell.font = Font(bold=True)
        if h.startswith("LLM_"):
            cell.fill = PatternFill("solid", fgColor="DDEBF7")   # LLM 결과: 파란색
        elif h in CHECK_COLS:
            cell.fill = PatternFill("solid", fgColor="FFF2CC")   # 연구자 입력: 노란색
    wrap = Alignment(wrap_text=True, vertical="top")
    for r in range(2, ws.max_row + 1):
        for h in ("문장", "LLM_근거"):
            ws.cell(row=r, column=headers.index(h) + 1).alignment = wrap
    ws.freeze_panes = "F2"
    ws.auto_filter.ref = ws.dimensions
    wb.save(path)


# ===============================================================
# 5. 실행
# ===============================================================
def main():
    base = pd.read_excel(INPUT_XLSX, sheet_name="태깅")
    base["파일"] = base["ID"].str.rsplit("-", n=1).str[0]   # B-2-3-007 → B-2-3
    RAW_DIR.mkdir(exist_ok=True)

    files = list(dict.fromkeys(base["파일"]))   # 순서를 유지한 중복 제거
    client = None
    total_in = total_out = 0
    for i, fk in enumerate(files, start=1):
        raw_path = RAW_DIR / f"{fk}.json"
        if raw_path.exists():                     # 이미 처리한 파일은 건너뜀
            print(f"[{i}/{len(files)}] {fk}: 이미 있음, 건너뜀")
            continue
        client = client or get_client()
        sents = base[base["파일"] == fk]
        try:
            res = tag_one_file(client, fk, sents)
        except Exception as e:                    # 실패해도 나머지는 계속 진행
            print(f"[{i}/{len(files)}] {fk}: 실패 → {e}")
            continue
        raw_path.write_text(json.dumps(res, ensure_ascii=False, indent=1), encoding="utf-8")
        total_in += res["_usage"]["input"]
        total_out += res["_usage"]["output"]
        print(f"[{i}/{len(files)}] {fk}: 문장 {len(sents)}개 → 오류 {len(res['errors'])}개")
        time.sleep(1)

    raw_by_file = {p.stem: json.loads(p.read_text(encoding="utf-8"))
                   for p in sorted(RAW_DIR.glob("*.json"))}
    missing = [f for f in files if f not in raw_by_file]
    if missing:
        print(f"\n아직 처리되지 않은 파일 {len(missing)}개: {missing}")
        print("→ 같은 명령을 다시 실행하면 빠진 파일만 처리합니다.")

    df = merge(base, raw_by_file)
    save_excel(df, OUTPUT_XLSX)

    # 실행 기록 (논문의 연구 방법·부록용)
    log = {"model": MODEL, "run_utc": datetime.now(timezone.utc).isoformat(),
           "files": len(raw_by_file), "tokens_this_run": {"input": total_in, "output": total_out},
           "system_prompt": SYSTEM_PROMPT, "schema": SCHEMA}
    Path("run_log.json").write_text(json.dumps(log, ensure_ascii=False, indent=1), encoding="utf-8")

    n_err = (df["LLM_하위범주"] != "").sum()
    print(f"\nLLM이 표시한 오류 {n_err}개 / 문장 {base.shape[0]}개")
    print(df.loc[df["LLM_하위범주"] != "", "LLM_하위범주"].value_counts().to_string())
    print(f"\n이번 실행 토큰: 입력 {total_in:,} / 출력 {total_out:,}")
    print(f"저장: {OUTPUT_XLSX}, run_log.json")


if __name__ == "__main__":
    main()
