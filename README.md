# learner-error-llm

한국어 모어 러시아어 학습자의 한→러 통역 발화(STT 전사본)에 나타난 문법 오류를
대규모 언어 모델(LLM)로 사전 주석하고, 연구자의 독립 태깅과 비교해
그 정확도를 검증하는 연구의 코드입니다.

## 포함된 것과 포함되지 않은 것

- 포함: 분석 스크립트(`.py`), LLM 실행 기록(`run_log.json`: 모델명, 실행 일시, 프롬프트 전문, 응답 형식)
- 미포함: 전사 파일, 주석 파일, LLM 응답 원본 등 학습자 발화가 들어 있는 모든 자료.
  연구 참여 동의의 범위에 따라 공개하지 않습니다.

## 자료와 파일 이름 규칙

- 전사 파일 이름: `학습자-학기-텍스트번호.txt` (예: `B-2-5.txt`). 텍스트 번호가 같으면 같은 원문입니다.
- 주석 양식과 LLM 1차 실행은 공통 텍스트 7개(2~8번), 6명분 42개 파일로 진행했습니다(`run_log.json`의 `files: 42`).
- 최종 분석 대상은 그중 학습자 5명(B, D, G, H, I)의 35개 텍스트, 12,211어절입니다.

## 실행 순서

| 단계 | 스크립트 | 하는 일 | 주요 결과물 |
|---|---|---|---|
| 1 | `data_size.py` | 전사 파일의 어절 수·문장 수 집계 | `data_size_report.csv` |
| 1 | `learner_stats.py` | 학습자별·텍스트별 규모, 공통 텍스트 확인 | `learner_stats.csv`, `text_matrix.csv` |
| 1 | `make_data_list.py` | 실제 파일 기준 데이터 목록 작성 | `data_list.xlsx` |
| 2 | `make_tagging_sheet.py` | 전사본을 문장 단위로 나눠 주석 양식 생성 | `tagging_sheet.xlsx` |
| 3 | (수작업) | 연구자가 텍스트 5를 독립적으로 태깅 | `gold_text5.xlsx` |
| 4 | `llm_pretag.py` | LLM 사전 태깅 (파일 단위 요청, 구조화 출력) | `tagging_sheet_llm.xlsx`, `llm_raw/`, `run_log.json` |
| 5 | `compare_gold_llm.py` | 텍스트 5에서 연구자 태깅과 LLM 결과 비교 | `compare_text5.xlsx` |
| 5 | `adjudicate.py` | 'LLM만' 항목의 판정을 반영해 정밀도·재현율 재계산 | `adjudicated_summary.xlsx` |
| 6 | `prefill_text5.py`, `fill_blanks.py` | 판정 결과와 연구자 확인 내용을 검증 열에 입력하는 보조 도구 | `tagging_sheet_llm_verified.xlsx` |
| 7 | `llm_run2.py` | 같은 조건으로 2차 실행, 실행 간 일관성 계산 | `llm_raw_run2/`, `consistency.xlsx` |
| 7 | (수작업) | 2차에만 표시된 항목을 연구자가 검증 | `run2_only_verify.xlsx` |
| 7 | `two_run_analysis.py` | 1차·2차·공통·합집합의 실제 오류 수와 정밀도 비교 | `two_run_summary.xlsx` |
| 8 | `final_analysis.py` | 정밀도, 재현율, 오류 분포 등 논문용 표 생성 | `final_tables*.xlsx` |

3단계(연구자 독립 태깅)는 반드시 4단계(LLM 실행)보다 먼저 끝냅니다.

## 실행 환경 (Google Colab)

```python
%cd /content/drive/MyDrive/learners_error
!pip install -q -U anthropic python-docx

import os
from google.colab import userdata
os.environ["ANTHROPIC_API_KEY"] = userdata.get("ANTHROPIC_API_KEY")   # 코랩 보안 비밀에 저장한 키

!python llm_pretag.py
!python compare_gold_llm.py gold_text5.xlsx tagging_sheet_llm.xlsx 5
!python adjudicate.py compare_text5_judged.xlsx
!python llm_run2.py
!python two_run_analysis.py consistency.xlsx run2_only_verify.xlsx tagging_sheet_llm_verified.xlsx
!python final_analysis.py tagging_sheet_llm_verified.xlsx gold_text5.xlsx BDGHI run2_only_verify.xlsx
```

`final_analysis.py`에서 LLM 성능 지표(정밀도·재현율)는 1차 실행 기준으로, 오류 분포는 1차와 2차 실행에서
검증된 실제 오류를 합쳐서 계산합니다.

API 키는 코드에 적지 않고 코랩의 보안 비밀에만 저장합니다.

## LLM 설정

- 모델: Claude Sonnet 5.5 (`claude-sonnet-5-5`), Anthropic API
- 처리 단위: 파일 1개(학습자 1명 × 텍스트 1개)를 한 번의 요청으로 전송
- 출력: JSON 스키마로 하위범주·표층유형·자기수정·확신도 값을 제한
- 이 모델은 temperature 등 표집 매개변수를 지정할 수 없어 기본값으로 실행했으며,
  결과의 변동은 같은 조건의 2차 실행(`llm_run2.py`)으로 측정했습니다.
- 프롬프트 전문은 `llm_pretag.py`의 `SYSTEM_PROMPT`와 `run_log.json`에 있습니다.

## 실행 간 일관성

같은 모델·프롬프트·입력으로 두 번 실행해 표시된 오류를 비교했습니다(분석 대상 5명, 35개 텍스트).

| 항목 | 값 |
|---|---|
| 1차 표시 / 2차 표시 | 304 / 314 |
| 두 번 모두 표시 | 276 |
| 일치도 = 2 × 공통 ÷ (1차 + 2차) | 0.893 |
| 1차 표시가 2차에도 나온 비율 | 0.908 |
| 확신도 '높음' / '낮음' 항목의 재표시율 | 0.954 / 0.791 |
| 공통 오류의 하위범주 일치 | 0.873 |

두 표시가 같은 오류인지는 "같은 문장 안에서 오류형태의 단어가 겹치는가"로 판단했습니다
(`compare_gold_llm.py`, `llm_run2.py`의 `overlap` 함수). 1차 표시 수는 같은 오류를 두 번 센 1건을 뺀 값입니다.

## 주석 체계

- 대범주: 격 / 일치 / 기타문법
- 하위범주 15개: 격-동사지배, 격-전치사지배, 격-형용사·명사지배, 격-수량표현, 격-부정생격, 격-기타,
  일치-성, 일치-수, 일치-격, 일치-주어술어, 기타-상, 기타-시제, 기타-전치사선택, 기타-어순, 기타-그외
- 표층유형(Dulay, Burt & Krashen 1982): 생략 / 첨가 / 오형성 / 어순
- 자기수정: 없음 / 수정성공 / 수정실패
- 검증 값: 정확 / 분류수정 / 오탐 / 중복. 오탐 중 메모가 'STT' 또는 '전사 오류'로 시작하는 것은
  전사 문제로 따로 집계합니다.
