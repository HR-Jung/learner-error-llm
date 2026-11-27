# -*- coding: utf-8 -*-
"""
러시아어 통역 전사본 데이터 규모 확인 스크립트
------------------------------------------------
사용법:
    python data_size.py 전사파일_폴더경로

지원 형식: .txt, .docx
결과: 화면에 파일별·전체 통계 출력 + data_size_report.csv 저장
"""

import sys            # 명령줄에서 입력한 폴더 경로를 읽기 위한 모듈
import re             # 정규표현식(문자 패턴 검색) 모듈
import csv            # 결과를 엑셀에서 열 수 있는 CSV 파일로 저장하는 모듈
from pathlib import Path        # 파일·폴더 경로를 다루는 모듈
from collections import Counter # 단어 빈도를 세는 도구

# ---------------------------------------------------------------
# 1. 패턴 정의
# ---------------------------------------------------------------
# 러시아어 단어: 키릴 문자(А-я, Ёё)가 1개 이상 이어진 것.
# 'кто-то', 'по-русски'처럼 하이픈으로 연결된 단어도 하나로 셉니다.
RU_WORD = re.compile(r"[А-Яа-яЁё]+(?:-[А-Яа-яЁё]+)*")

# 한글이 섞여 있는지(예: 원문, 메모) 확인하기 위한 패턴
KO_WORD = re.compile(r"[가-힣]+")

# 라틴 문자 단어(영어 고유명사, 약어 등)
LAT_WORD = re.compile(r"[A-Za-z]+")

# 문장 경계: 마침표, 물음표, 느낌표, 말줄임표 뒤
# ※ 전사본에 구두점이 거의 없다면 문장 수는 실제보다 적게 나옵니다.
SENT_END = re.compile(r"[.!?…]+")


# ---------------------------------------------------------------
# 2. 파일 읽기 함수
# ---------------------------------------------------------------
def read_text(path: Path) -> str:
    """파일 확장자에 따라 텍스트를 읽어 하나의 문자열로 돌려줍니다."""
    if path.suffix.lower() == ".txt":
        # 인코딩 문제 대비: UTF-8 → 실패하면 CP1251(러시아어 윈도우)
        # → CP949(한국어 윈도우) 순서로 시도합니다.
        for enc in ("utf-8-sig", "cp1251", "cp949"):
            try:
                return path.read_text(encoding=enc)
            except UnicodeDecodeError:
                continue
        raise ValueError(f"인코딩을 알 수 없음: {path.name}")

    if path.suffix.lower() == ".docx":
        # python-docx 라이브러리가 필요합니다: pip install python-docx
        from docx import Document
        doc = Document(path)
        # 워드 파일의 문단(paragraph)들을 줄바꿈으로 이어 붙입니다.
        return "\n".join(p.text for p in doc.paragraphs)

    return ""  # 그 밖의 형식은 건너뜁니다.


# ---------------------------------------------------------------
# 3. 한 파일의 통계를 계산하는 함수
# ---------------------------------------------------------------
def analyze(text: str) -> dict:
    ru_words = RU_WORD.findall(text)                 # 러시아어 단어 목록
    ru_lower = [w.lower() for w in ru_words]         # 대소문자 통일
    lines = [l for l in text.splitlines() if l.strip()]  # 빈 줄 제외
    sentences = [s for s in SENT_END.split(text) if RU_WORD.search(s)]

    return {
        "lines": len(lines),                     # 비어 있지 않은 줄 수
        "sentences": len(sentences),             # 문장 수(구두점 기준)
        "ru_tokens": len(ru_words),              # 러시아어 어절(토큰) 수
        "ru_types": len(set(ru_lower)),          # 서로 다른 어형 수
        "ko_tokens": len(KO_WORD.findall(text)), # 한글 어절 수(섞여 있는지 확인용)
        "lat_tokens": len(LAT_WORD.findall(text)),
        "chars": len(text),                      # 전체 글자 수
        "_words": ru_lower,                      # 전체 합산용(CSV에는 저장 안 함)
    }


# ---------------------------------------------------------------
# 4. 메인 실행부
# ---------------------------------------------------------------
def main():
    if len(sys.argv) < 2:
        print("사용법: python data_size.py 전사파일_폴더경로")
        sys.exit(1)

    folder = Path(sys.argv[1])
    # 하위 폴더까지 모두 뒤져 .txt와 .docx 파일을 찾습니다.
    files = sorted(p for p in folder.rglob("*")
                   if p.suffix.lower() in (".txt", ".docx")
                   and not p.name.startswith("~$"))  # 워드 임시파일 제외

    if not files:
        print("전사 파일(.txt/.docx)을 찾지 못했습니다.")
        sys.exit(1)

    rows = []
    all_words = Counter()
    for f in files:
        stats = analyze(read_text(f))
        all_words.update(stats.pop("_words"))
        stats["file"] = str(f.relative_to(folder))
        # 형태 다양성(TTR) = 서로 다른 어형 수 / 전체 어절 수
        stats["TTR"] = round(stats["ru_types"] / stats["ru_tokens"], 3) if stats["ru_tokens"] else 0
        rows.append(stats)

    # ---- 파일별 출력 ----
    print(f"\n{'파일':<35}{'줄':>6}{'문장':>7}{'러 어절':>9}{'어형':>7}{'TTR':>7}{'한글':>6}")
    print("-" * 77)
    for r in rows:
        print(f"{r['file'][:34]:<35}{r['lines']:>6}{r['sentences']:>7}"
              f"{r['ru_tokens']:>9}{r['ru_types']:>7}{r['TTR']:>7}{r['ko_tokens']:>6}")

    # ---- 전체 합계 ----
    total = lambda k: sum(r[k] for r in rows)
    tokens = total("ru_tokens")
    print("-" * 77)
    print(f"파일 수            : {len(rows)}")
    print(f"러시아어 어절 수   : {tokens:,}")
    print(f"서로 다른 어형 수  : {len(all_words):,}")
    print(f"문장 수(구두점 기준): {total('sentences'):,}")
    print(f"파일당 평균 어절   : {tokens / len(rows):,.1f}")
    print(f"한글 어절 수       : {total('ko_tokens'):,}  (0이 아니면 한국어가 섞여 있음)")
    print("\n최빈 단어 20개:", ", ".join(f"{w}({c})" for w, c in all_words.most_common(20)))

    # ---- CSV 저장 ----
    out = Path("data_size_report.csv")
    cols = ["file", "lines", "sentences", "ru_tokens", "ru_types", "TTR",
            "ko_tokens", "lat_tokens", "chars"]
    with out.open("w", newline="", encoding="utf-8-sig") as fh:  # utf-8-sig: 엑셀에서 한글·키릴 안 깨짐
        w = csv.DictWriter(fh, fieldnames=cols)
        w.writeheader()
        w.writerows(rows)
    print(f"\n파일별 결과 저장: {out.resolve()}")


if __name__ == "__main__":
    main()
