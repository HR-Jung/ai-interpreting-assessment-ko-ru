# -*- coding: utf-8 -*-
"""
build_consensus.py
==================
R1·R2 평가지와 채워진 합의 작업지를 합쳐 '합의본'을 만듭니다. AI와 비교하는 기준 자료입니다.

합치는 규칙
-----------
정보단위 판정
  - 두 평가자 판정이 같으면 그 판정. 근거 인용은 R1(비었으면 R2) 것을 씀
  - 다르거나 한쪽이 빈칸이면 작업지의 '합의 판정'. 근거 인용은 합의 판정과 같은 판정을 한 평가자의 것을 씀
    (이번 작업지에서는 '합의 근거 인용' 칸에 인용 대신 합의 이유가 적혀 있어, 그 칸은 합의 메모로 옮김)
구간 점수
  - 두 점수가 같으면 그 점수, 다르면 작업지의 '합의 내용'·'합의 표현'
  - 합의 칸이 비어 있으면 None(미결)으로 두고 목록에 표시 → 분석에서는 그 구간을 뺌
표현 오류
  - 표현오류_대조 시트에는 두 평가자의 오류가 모두(짝지어졌든 아니든) 들어 있으므로,
    '채택'인 행만 합의 오류로 씀(합의 인용·유형·심각도). '삭제'와 미결 행은 넣지 않음

결과
  합의본_T01.xlsx : 내용판정 / 구간점수 / 표현오류 / 미결 시트
  (분석 코드는 load_consensus()로 이 결과를 load_ratings.load()와 같은 모양의 자료로 받습니다)
"""

import argparse
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font

from load_ratings import clean, load, to_int


def build(r1: Path, r2: Path, sheet: Path) -> tuple[dict, list]:
    A, B = load(r1), load(r2)
    wb = load_workbook(sheet, data_only=True)
    pending = []

    # ---- 정보단위 ----
    cons_iu = {}
    for r in wb["정보단위_불일치"].iter_rows(min_row=2, values_only=True):
        if r[0]:
            cons_iu[(clean(r[0]), clean(r[2]))] = {"judgment": clean(r[13]), "note": " ".join(x for x in [clean(r[14]), clean(r[15])] if x)}
    judgments = {}
    for k, ja in A["judgments"].items():
        jb = B["judgments"][k]
        rec = dict(ja)
        if ja["judgment"] == jb["judgment"] and ja["judgment"]:
            rec["evidence"] = ja["evidence"] or jb["evidence"]; rec["memo"] = ""; rec["source"] = "일치"
        else:
            c = cons_iu.get(k)
            if not c or not c["judgment"]:
                pending.append(["정보단위", k[0], k[1], "합의 판정 빈칸"]); rec["judgment"] = ""
            else:
                rec["judgment"] = c["judgment"]
                rec["evidence"] = (ja["evidence"] if ja["judgment"] == c["judgment"] else
                                   jb["evidence"] if jb["judgment"] == c["judgment"] else ja["evidence"] or jb["evidence"])
                if rec["judgment"] == "누락":
                    rec["evidence"] = ""
                rec["memo"] = c["note"]; rec["source"] = "합의"
        judgments[k] = rec

    # ---- 구간 점수 ----
    cons_sc = {}
    for r in wb["구간점수_불일치"].iter_rows(min_row=2, values_only=True):
        if r[0]:
            cons_sc[(clean(r[0]), clean(r[1]))] = (to_int(r[10]), to_int(r[11]), clean(r[12]))
    segments = {}
    for k, va in A["segments"].items():
        vb = B["segments"][k]
        rec = {"text": va["text"], "errors": [], "memo": "", "row": va["row"]}
        for i, key in enumerate(["content", "expression"]):
            if va[key] == vb[key] and va[key] is not None:
                rec[key] = va[key]
            else:
                c = cons_sc.get(k)
                v = c[i] if c else None
                if v is None and va[key] is None and vb[key] is None:
                    v = None                      # 두 평가자 모두 빈칸(통역 없는 구간의 표현 점수)
                elif v is None:
                    pending.append(["구간점수", k[0], k[1], f"합의 {'내용' if i == 0 else '표현'} 점수 빈칸"])
                rec[key] = v
        segments[k] = rec

    # ---- 표현 오류 ----
    for r in wb["표현오류_대조"].iter_rows(min_row=2, values_only=True):
        if not r[0]:
            continue
        k = (clean(r[0]), clean(r[1]))
        decision = clean(r[10])
        if decision == "채택":
            segments[k]["errors"].append({"quote": clean(r[11]), "type": clean(r[12]), "severity": clean(r[13]),
                                          "slot": len(segments[k]["errors"]) + 1, "status": clean(r[3]), "memo": clean(r[14])})
        elif decision != "삭제":
            pending.append(["표현오류", k[0], k[1], f"채택 여부 빈칸 ({clean(r[3])}: {clean(r[4]) or clean(r[7])} / {clean(r[5]) or clean(r[8])})"])
    return {"segments": segments, "judgments": judgments}, pending


def save(cons: dict, pending: list, out: Path) -> None:
    wb = Workbook()
    ws = wb.active; ws.title = "내용판정"
    ws.append(["perf_id", "seg_id", "iu_id", "중요도", "정보단위", "판정", "근거 인용", "출처", "합의 메모"])
    for (p, u), v in sorted(cons["judgments"].items()):
        ws.append([p, v["seg_id"], u, v["importance"], v["iu_text"], v["judgment"], v["evidence"], v.get("source", ""), v.get("memo", "")])
    ws = wb.create_sheet("구간점수")
    ws.append(["perf_id", "seg_id", "내용 점수", "표현 점수", "학생 통역"])
    for (p, s), v in sorted(cons["segments"].items()):
        ws.append([p, s, v["content"], v["expression"], v["text"]])
    ws = wb.create_sheet("표현오류")
    ws.append(["perf_id", "seg_id", "인용", "유형", "심각도", "합의 전 상태", "메모"])
    for (p, s), v in sorted(cons["segments"].items()):
        for e in v["errors"]:
            ws.append([p, s, e["quote"], e["type"], e["severity"], e.get("status", ""), e.get("memo", "")])
    ws = wb.create_sheet("미결")
    ws.append(["시트", "perf_id", "위치", "내용"])
    for r in pending:
        ws.append(r)
    for w in wb:
        for c in w[1]:
            c.font = Font(bold=True)
    wb.save(out)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--r1", required=True); ap.add_argument("--r2", required=True)
    ap.add_argument("--sheet", required=True); ap.add_argument("--out", required=True)
    a = ap.parse_args()
    cons, pending = build(Path(a.r1), Path(a.r2), Path(a.sheet))
    save(cons, pending, Path(a.out))
    from collections import Counter
    print("판정 분포:", Counter(v["judgment"] for v in cons["judgments"].values()))
    print("오류 수:", sum(len(v["errors"]) for v in cons["segments"].values()),
          "| 문법·어휘:", sum(1 for v in cons["segments"].values() for e in v["errors"] if e["type"].startswith(("문법-", "어휘-"))))
    print("미결:", pending)


if __name__ == "__main__":
    main()
