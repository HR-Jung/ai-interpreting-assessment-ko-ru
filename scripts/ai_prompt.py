# -*- coding: utf-8 -*-
"""
ai_prompt.py
============
AI(LLM) 평가자에게 보낼 프롬프트

원칙 (연구 설계 3.4절)
----------------------
- 인간 평가자에게 준 한국어 지침을 그대로 씁니다. 판정 값·중요도·오류 유형·심각도·구간 점수 기술문·판정 규칙은
  make_rating_workbook.py 에 있는 것을 불러와 쓰므로, 평가지와 프롬프트가 어긋날 일이 없습니다.
- 한 번의 호출에서 학생 한 명을 평가. 입력은 (1) 시험 원고 전체, (2) 정보단위 목록(T01: 59개)과 중요도,
  (3) 그 학생의 구간별 전사.
- 출력은 JSON 하나로 고정(키는 영어, 값은 한국어 지침의 용어 그대로).

이 파일은 프롬프트 '문자열'만 만들고 API 호출은 run_ai_eval.py 가 합니다.
"""

import csv
import json
from pathlib import Path

# 평가지와 같은 정의를 가져옵니다(같은 폴더의 make_rating_workbook.py).
from make_rating_workbook import (CONTENT_DEFS, CONTENT_LABELS, EVIDENCE_RULES, CONTENT_SCORE_DEFS, EXPR_SCORE_DEFS,
                                  EXPRESSION_DEFS, EXPRESSION_TYPES, IMPORTANCE_DEFS, JUDGING_RULES,
                                  SEVERITY, SEVERITY_DEFS)


def read_csv(path: Path) -> list[dict]:
    with path.open(encoding="utf-8-sig") as f:
        return list(csv.DictReader(f))


def load_task(clean_dir: Path, task: str) -> dict:
    """
    평가에 필요한 자료를 한 번에 읽어 사전으로 돌려줍니다.
      sentences : 원고 문장 목록 (seg_id, sent_id, text)
      ius       : 정보단위 목록 (iu_id, seg_id, iu_text, importance, …)
      aligned   : 학생별·구간별 전사 (perf_id, seg_id, target_text, row_state)
    """
    clean_dir = Path(clean_dir)
    return {
        "sentences": read_csv(clean_dir / f"{task}_원문정본_문장.csv"),
        "ius": read_csv(clean_dir / f"{task}_정보단위_확정.csv"),
        "aligned": read_csv(clean_dir / f"{task}_구간정렬.csv"),
    }


def seg_ids_of(data: dict) -> list[str]:
    return sorted({s["seg_id"] for s in data["sentences"]})


def transcript_rows(data: dict, perf_id: str) -> list[dict]:
    """한 학생의 구간별 전사를 구간 순서(S01…)로."""
    return sorted([a for a in data["aligned"] if a["perf_id"] == perf_id], key=lambda a: a["seg_id"])


# ---------------------------------------------------------------------------
# 출력 형식 (JSON). 키는 영어, 값은 지침의 용어를 그대로 씁니다.
# ---------------------------------------------------------------------------
OUTPUT_SCHEMA_TEXT = """
{
  "segment_scores": [            // 구간마다 하나씩, 구간 수와 같아야 함
    {"seg_id": "S01", "content": 1~4의 정수, "expression": 1~4의 정수 또는 null(통역이 전혀 없는 구간)}
  ],
  "iu_judgments": [              // 정보단위마다 하나씩, 정보단위 수와 같아야 함
    {"iu_id": "U01", "judgment": "정확" | "부분 전달" | "누락" | "오역" | "왜곡",
     "evidence": "판정 근거가 된 통역 부분을 전사에서 그대로 복사(누락이면 빈 문자열, 다른 구간이면 앞에 [S03]처럼 구간 번호)",
     "note": "필요할 때만 짧게"}
  ],
  "expression_errors": [         // 찾은 오류마다 하나씩, 없으면 빈 배열
    {"seg_id": "S03", "quote": "오류가 있는 부분을 전사에서 그대로 복사",
     "type": "유형 목록에 있는 값 그대로", "severity": "경미" | "중대" | null(내용-첨가일 때),
     "correction": "고친 형태(선택)"}
  ]
}
""".strip()


def build_prompt(data: dict, perf_id: str) -> str:
    """학생 perf_id 한 명을 평가하는 프롬프트 전문을 만듭니다."""
    seg_ids = seg_ids_of(data)
    rows = transcript_rows(data, perf_id)

    # --- 1. 원고 (구간별) ---
    src_lines = []
    for sg in seg_ids:
        sents = [s["text"] for s in data["sentences"] if s["seg_id"] == sg]
        src_lines.append(f"[{sg}] " + " ".join(sents))

    # --- 2. 정보단위 ---
    iu_lines = [f"{u['iu_id']} ({u['seg_id']}, {u['importance']}): {u['iu_text']}" for u in data["ius"]]

    # --- 3. 학생 전사 ---
    tr_lines = []
    for a in rows:
        if a["target_text"]:
            tr_lines.append(f"[{a['seg_id']}] {a['target_text']}")
        else:
            tr_lines.append(f"[{a['seg_id']}] (이 구간의 통역 없음 — 앞뒤 구간에 해당 내용이 있는지 확인)")

    # --- 4. 지침 (평가지의 안내 시트와 같은 내용) ---
    g = []
    g.append("당신은 한국어→러시아어 동시통역을 평가하는 평가자입니다. 아래 지침에 따라 학생 한 명의 통역 전사를 평가하고, "
             "결과를 지정한 JSON 형식으로만 출력합니다. JSON 밖에 다른 글을 쓰지 않습니다.")
    g.append("평가 기준은 '시험 원고'입니다. 전사는 발화된 그대로이며, ' / '(앞뒤 공백이 있는 빗금)는 학생이 스스로 고친 지점입니다.")
    g.append("")
    g.append("## 평가 순서")
    g.append("1. 전사를 끝까지 읽습니다.")
    g.append("2. 구간마다 내용 점수와 표현 점수를 따로 1~4점으로 매깁니다. 정보단위를 판정하기 전에, 그 구간을 청자로서 들었을 때의 전체 인상으로 매깁니다.")
    g.append("3. 정보단위마다 판정을 하나 고르고, 근거가 된 통역 부분을 전사에서 그대로 복사합니다. 동시통역은 원문보다 늦게 나오므로 해당 구간뿐 아니라 앞뒤 구간의 전사도 확인합니다.")
    g.append("4. 러시아어 문법·어휘 오류를 하나씩 기록합니다(오류 부분 인용, 유형, 심각도). 시험 원고에 없는 내용을 덧붙인 경우도 '내용-첨가'로 기록합니다.")
    g.append("")
    g.append("## 판정 규칙")
    # 평가지(엑셀)의 시트 이름이 들어간 표현은 프롬프트에 맞게 바꿉니다. 규칙의 내용은 같습니다.
    fix = {"('원문정본' 시트, 통역 시트의 원문 열)": "(아래 '시험 원고')",
           "오류 칸에 '내용-첨가'로": "expression_errors에 type '내용-첨가'로",
           "요약 시트에서 자동으로 세며": "따로 세며",
           "'문법-어순·문장 구조'로 기록합니다": "type '문법-어순·문장 구조'로 기록합니다"}
    for r in JUDGING_RULES:
        for a, b in fix.items():
            r = r.replace(a, b)
        g.append(f"- {r}")
    g.append("")
    g.append("## 정보단위 판정 값 (하나만 고름)")
    g += [f"- {k}: {v.replace('표현오류 시트에 따로 기록', 'expression_errors에 따로 기록')}" for k, v in CONTENT_DEFS]
    g.append("- 판정 예: '2019년 45만 명이 러시아 방문' → 통역에 'в 2019 году 450 тысяч'가 있으면 '정확', 수치가 다르면 '오역', 연도·수치가 모두 없으면 '누락'.")
    g.append("- 판정 예: '2019년 카자흐스탄 누르술탄의 제12차 포럼' → 연도와 회차는 있는데 지명이 빠졌으면 '부분 전달', 회차가 틀렸으면 '오역'.")
    g.append("- 판정 예: '꾸준히 증가'를 '조금 늘었다'로 옮겼으면 정보는 대응되지만 정도가 바뀌었으므로 '왜곡'.")
    g.append("")
    g.append("## 근거 인용(evidence) 작성법 — 인간 평가자와 같은 규칙")
    # 사람용 문구의 '메모 칸'을 JSON의 note로 바꿔 줍니다. 규칙 내용은 같습니다.
    g += [f"- {r.replace('메모 칸에', 'note에').replace('메모에', 'note에')}" for r in EVIDENCE_RULES]
    g.append("")
    g.append("## 정보단위 중요도 (참고용, 판정 값에는 영향 없음)")
    g += [f"- {k}: {v}" for k, v in IMPORTANCE_DEFS]
    g.append("")
    g.append("## 표현 오류 유형 (type 값은 아래 목록의 글자 그대로)")
    g += [f"- {t}" for t in EXPRESSION_TYPES]
    g += [f"- {k}: {v}" for k, v in EXPRESSION_DEFS]
    g.append("")
    g.append("## 심각도")
    g += [f"- {k}: {v}" for k, v in SEVERITY_DEFS]
    g.append("")
    g.append("## 구간 점수 — 내용 (1~4)")
    g += [f"- {k}점: {v}" for k, v in CONTENT_SCORE_DEFS]
    g.append("## 구간 점수 — 표현 (1~4)")
    g += [f"- {k}점: {v}" for k, v in EXPR_SCORE_DEFS]
    g.append("- 통역이 전혀 없는 구간은 내용 1점, 표현은 null.")
    guide = "\n".join(g)

    prompt = f"""{guide}

## 출력 형식
아래 구조의 JSON 하나만 출력합니다(주석은 설명이며 출력에는 넣지 않음). segment_scores는 구간 {len(seg_ids)}개, iu_judgments는 정보단위 {len(data['ius'])}개를 빠짐없이, 각각 한 번씩 포함해야 합니다. evidence와 quote는 전사에 있는 글자 그대로 복사합니다(바꿔 쓰지 않음).
{OUTPUT_SCHEMA_TEXT}

# 시험 원고 (구간별)
{chr(10).join(src_lines)}

# 정보단위 (번호 (구간, 중요도): 내용)
{chr(10).join(iu_lines)}

# 학생 {perf_id}의 통역 전사 (구간별)
{chr(10).join(tr_lines)}
"""
    return prompt


if __name__ == "__main__":
    # 확인용: 프롬프트를 파일로 써 봅니다.  python ai_prompt.py <clean_dir> <task> <perf_id> <out.txt>
    import sys
    d = load_task(Path(sys.argv[1]), sys.argv[2])
    Path(sys.argv[4]).write_text(build_prompt(d, sys.argv[3]), encoding="utf-8")
    print("저장:", sys.argv[4])
