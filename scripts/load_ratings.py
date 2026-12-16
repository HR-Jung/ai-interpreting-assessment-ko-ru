# -*- coding: utf-8 -*-
"""
load_ratings.py
===============
평가자가 채운 평가지(평가지_T01_R?.xlsx)를 읽어 파이썬 자료로 바꾸고, 빠진 곳·형식 오류를 점검합니다.
일치도 계산(agreement.py)과 합의본 작성(make_consensus_sheet.py)이 이 파일의 함수를 씁니다.

읽어 오는 것
  segments[(perf_id, seg_id)]  = {"content": 1~4|None, "expression": 1~4|None, "text": 통역문,
                                  "errors": [{"quote", "type", "severity", "slot"}], "memo": 메모, "row": 엑셀 행 번호}
  judgments[(perf_id, iu_id)]  = {"seg_id", "importance", "iu_text", "judgment", "evidence", "memo", "row"}

점검 항목 (check 함수)
  - 구간 점수 빈칸·범위 밖 값(통역이 없는 구간의 표현 점수 빈칸은 허용)
  - 정보단위 판정 빈칸·목록 밖 값
  - 판정이 '누락'이 아닌데 근거 인용이 빈칸 / '누락'인데 근거 인용이 있음
  - 근거 인용이 그 학생의 전사에 없음 ([S03] 앞표시와 '…' 줄임은 허용)
  - 오류 칸: 인용은 있는데 유형이 없음, 유형은 있는데 인용이 없음, 문법·어휘 오류인데 심각도 없음
"""

import re
from pathlib import Path

from openpyxl import load_workbook

CONTENT_LABELS = ["정확", "부분 전달", "누락", "오역", "왜곡"]


def to_int(v):
    """'4'처럼 글자로 들어간 점수도 정수로 바꿉니다. 빈칸·이상한 값은 None."""
    if v is None or str(v).strip() == "":
        return None
    try:
        f = float(str(v).strip())
        return int(f) if f.is_integer() else None
    except ValueError:
        return None


def clean(v) -> str:
    return "" if v is None else str(v).strip()


def norm(text: str) -> str:
    """비교용: ' / ' 표시·공백·구두점·대소문자를 지우고 글자만 남깁니다(run_ai_eval.py와 같은 규칙)."""
    text = text.replace(" / ", " ")
    text = re.sub(r"[^\w]+", "", text, flags=re.UNICODE)
    return text.casefold().replace("ё", "е")   # ё와 е는 같은 글자로 봄(타자 습관 차이)


def strip_seg_prefix(q: str) -> str:
    return re.sub(r"^\s*\[\s*S\d+\s*\]\s*", "", q)


def found_in(quote: str, haystack_norm: str) -> bool:
    """
    인용이 전사에 있는지 봅니다.
    - [S03] 같은 구간 표시는 앞에 오든 중간에 오든 '조각 나누기'로 봅니다
      (여러 구간에 걸친 인용: 'на шестом форуме, [S02] на Восточном …').
    - '…'나 '...'로 줄였으면, 줄임표로 나뉜 조각이 각각 전사에 있으면 통과로 봅니다.
    """
    pieces = [norm(x) for x in re.split(r"…|\.\.\.|\[\s*S\d+\s*\]", quote)]
    pieces = [x for x in pieces if x]
    return bool(pieces) and all(x in haystack_norm for x in pieces)


def load(path: Path) -> dict:
    wb = load_workbook(path, data_only=True)
    # --- 통역 시트: 점수와 오류 칸 ---
    ws = wb["통역"]
    head = [clean(c.value) for c in ws[1]]
    col = {h: i for i, h in enumerate(head)}
    n_slots = sum(1 for h in head if re.fullmatch(r"오류 \d+ 인용", h))
    segments = {}
    for r, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
        perf, seg = clean(row[col["perf_id"]]), clean(row[col["seg_id"]])
        if not perf:
            continue
        errs = []
        for k in range(1, n_slots + 1):
            q = clean(row[col[f"오류 {k} 인용"]])
            t = clean(row[col[f"오류 {k} 유형"]])
            s = clean(row[col[f"오류 {k} 심각도"]])
            if q or t or s:
                errs.append({"quote": q, "type": t, "severity": s, "slot": k})
        segments[(perf, seg)] = {
            "content": to_int(row[col["내용 점수(1~4)"]]),
            "expression": to_int(row[col["표현 점수(1~4)"]]),
            "content_raw": clean(row[col["내용 점수(1~4)"]]),
            "expression_raw": clean(row[col["표현 점수(1~4)"]]),
            "text": clean(row[col["학생 통역"]]),
            "errors": errs, "memo": clean(row[col["메모"]]), "row": r,
        }
    # --- 내용판정 시트 ---
    ws = wb["내용판정"]
    head = [clean(c.value) for c in ws[1]]
    col = {h: i for i, h in enumerate(head)}
    judgments = {}
    for r, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
        perf, iu = clean(row[col["perf_id"]]), clean(row[col["iu_id"]])
        if not perf:
            continue
        judgments[(perf, iu)] = {
            "seg_id": clean(row[col["seg_id"]]), "importance": clean(row[col["중요도"]]),
            "iu_text": clean(row[col["정보단위"]]), "judgment": clean(row[col["판정"]]),
            "evidence": clean(row[col["근거 인용"]]), "memo": clean(row[col["메모"]]), "row": r,
        }
    return {"segments": segments, "judgments": judgments}


def full_transcript(data: dict, perf: str) -> str:
    return " ".join(v["text"] for (p, _), v in sorted(data["segments"].items()) if p == perf)


def check(data: dict, label: str) -> list[list]:
    """점검에 걸린 항목 목록: [평가자, 시트, 학생, 위치, 문제, 내용]"""
    out = []
    segs, judg = data["segments"], data["judgments"]
    hay = {p: norm(full_transcript(data, p)) for p in {k[0] for k in segs}}
    for (p, s), v in sorted(segs.items()):
        if v["content"] is None or not 1 <= v["content"] <= 4:
            out.append([label, "통역", p, s, "내용 점수 빈칸/범위 밖", v["content_raw"]])
        if v["expression"] is None:
            if v["text"]:
                out.append([label, "통역", p, s, "표현 점수 빈칸(통역 있음)", v["expression_raw"]])
        elif not 1 <= v["expression"] <= 4:
            out.append([label, "통역", p, s, "표현 점수 범위 밖", v["expression_raw"]])
        for e in v["errors"]:
            where = f"{s} 오류 {e['slot']}"
            if e["quote"] and not e["type"]:
                out.append([label, "통역", p, where, "오류 인용은 있는데 유형 없음", e["quote"][:40]])
            if e["type"] and not e["quote"] and not e["type"].startswith("내용-"):
                out.append([label, "통역", p, where, "유형은 있는데 인용 없음", e["type"]])
            if e["type"].startswith(("문법-", "어휘-")) and not e["severity"]:
                out.append([label, "통역", p, where, "심각도 없음", e["type"]])
            if e["quote"] and not found_in(e["quote"], hay[p]):
                out.append([label, "통역", p, where, "오류 인용이 전사에 없음", e["quote"][:60]])
    for (p, u), v in sorted(judg.items()):
        j, ev = v["judgment"], v["evidence"]
        if j not in CONTENT_LABELS:
            out.append([label, "내용판정", p, u, "판정 빈칸/목록 밖", j])
            continue
        if j != "누락" and not ev:
            out.append([label, "내용판정", p, u, f"근거 인용 빈칸({j})", ""])
        if j == "누락" and ev:
            out.append([label, "내용판정", p, u, "누락인데 근거 인용 있음", ev[:60]])
        if ev and not found_in(ev, hay[p]):
            out.append([label, "내용판정", p, u, "근거 인용이 전사에 없음", ev[:60]])
    return out
