# -*- coding: utf-8 -*-
"""
make_consensus_sheet.py
=======================
두 평가자(R1·R2)의 평가지를 비교해 '합의 작업지'를 만듭니다. 합의 회의에서는 이 파일만 보면 됩니다.

시트 구성
  안내            : 합의 방법
  정보단위_불일치 : 두 판정이 다르거나 한쪽이 빈 단위만. '합의 판정'과 '합의 근거 인용'을 채움
  구간점수_불일치 : 내용 또는 표현 점수가 다르거나 빈 구간만. 2점 이상 차이는 주황색(먼저 논의)
  표현오류_대조   : 모든 오류를 같은 구간 안에서 짝지어 나란히 보여 줌
                    - 일치(유형·심각도 같음): 회색, 합의 칸이 미리 채워져 있음
                    - 유형 다름 / 심각도 다름 / R1만 / R2만: 합의 칸을 채움
  일치도_R1R2     : 합의 전 두 평가자의 일치도 (연구문제 1의 인간–인간 기준선)

두 사람이 같은 판정·점수를 준 항목은 이 파일에 나오지 않고, 나중에 합의본을 만들 때(merge 단계) 그대로 들어갑니다.

실행: python make_consensus_sheet.py --r1 R1.xlsx --r2 R2.xlsx --out 합의작업지_T01.xlsx
"""

import argparse
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

from agreement import CONTENT_LABELS, all_metrics, bootstrap, confusion, error_stats, iu_pairs, match_errors
from load_ratings import load

EXPRESSION_TYPES = [
    "문법-격 지배", "문법-일치(성·수·격)", "문법-동사(상·시제·태)", "문법-전치사", "문법-어순·문장 구조",
    "문법-기타(어형·수 등)", "어휘-연어", "어휘-부자연스러운 어휘(의미 유지)", "어휘-용어·고유명사(형태·표기)",
    "어휘-문체·격식", "어휘-기타", "내용-첨가",
]
FONT = "Arial"
HEAD = PatternFill("solid", fgColor="D9D9D9")
INPUT = PatternFill("solid", fgColor="FFF2CC")
AGREE = PatternFill("solid", fgColor="EDEDED")
PRIORITY = PatternFill("solid", fgColor="F8CBAD")
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
WRAP = Alignment(wrap_text=True, vertical="top")


def table(ws, header, rows, widths, input_cols=(), fills=None):
    ws.append(header)
    for c in ws[1]:
        c.font = Font(name=FONT, bold=True); c.fill = HEAD; c.border = BORDER; c.alignment = WRAP
    for i, r in enumerate(rows):
        ws.append(r)
        for c in ws[ws.max_row]:
            c.font = Font(name=FONT); c.border = BORDER; c.alignment = WRAP
            if c.column in input_cols:
                c.fill = INPUT
            elif fills and fills[i]:
                c.fill = fills[i]
    for k, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(k)].width = w
    ws.freeze_panes = "A2"


def dropdown(ws, col, values, last):
    dv = DataValidation(type="list", formula1='"' + ",".join(values) + '"', allow_blank=True)
    ws.add_data_validation(dv)
    dv.add(f"{col}2:{col}{max(last, 2)}")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--r1", required=True); ap.add_argument("--r2", required=True); ap.add_argument("--out", required=True)
    args = ap.parse_args()
    A, B = load(Path(args.r1)), load(Path(args.r2))
    perfs = sorted({p for p, _ in A["segments"]})
    # 원문 구간 글은 평가지의 통역 시트 C열에서 가져옵니다.
    ws0 = load_workbook(args.r1, data_only=True)["통역"]
    src = {(r[0], r[1]): r[2] for r in ws0.iter_rows(min_row=2, values_only=True) if r[0]}

    wb = Workbook()
    # ---------------- 안내 ----------------
    ws = wb.active; ws.title = "안내"
    guide = [
        ("합의 작업지 (T01)", True),
        ("두 분이 함께 보면서 연노랑 칸을 채웁니다. 두 분의 판정이 같았던 항목은 이 파일에 없으며, 합의본에 그대로 들어갑니다.", False),
        ("", False),
        ("1. 정보단위_불일치", True),
        ("두 판정이 다르거나 한쪽이 비어 있는 단위만 모았습니다. '합의 판정'을 고르고, '합의 근거 인용'에 근거 구절을 적습니다(전사에서 그대로 복사, 누락이면 비움).", False),
        ("합의할 때 지침(평가지 안내 시트) 어느 규칙을 적용했는지 '합의 메모'에 짧게 적어 두면 논문의 불일치 분석에 쓸 수 있습니다(예: '열거 규칙', '수치 규칙').", False),
        ("", False),
        ("2. 구간점수_불일치", True),
        ("내용 또는 표현 점수가 다르거나 빈 구간만 모았습니다. 주황색 행은 2점 이상 차이가 나는 구간이니 먼저 논의합니다. 1점 차이는 짧게 정하시면 됩니다.", False),
        ("합의 칸 두 개(내용, 표현)를 모두 채웁니다. 한쪽 점수만 달랐다면 같았던 점수를 그대로 적습니다(미리 채워 두었습니다).", False),
        ("", False),
        ("3. 표현오류_대조", True),
        ("모든 오류를 같은 구간 안에서 인용이 겹치는 것끼리 짝지어 나란히 놓았습니다. 상태 열을 보고 판단합니다.", False),
        ("· 일치(회색): 유형·심각도가 같은 짝. 합의 칸이 미리 채워져 있으니 확인만 합니다.", False),
        ("· 유형 다름 / 심각도 다름: 하나로 정해 '합의 유형', '합의 심각도'를 고칩니다.", False),
        ("· R1만 / R2만: 한 분만 기록한 오류. 오류로 볼지 '채택 여부'에서 채택/삭제를 고르고, 채택이면 유형·심각도를 정합니다.", False),
        ("· 짝짓기는 인용 글자가 절반 이상 겹치는지로 자동 판단했습니다. 같은 오류인데 짝이 안 지어졌으면(인용 범위가 크게 달라서) 두 행 중 하나를 '삭제'로 하고 나머지를 채택하면 됩니다.", False),
        ("", False),
        ("4. 일치도_R1R2", True),
        ("합의하기 전 두 분의 일치도입니다. 합의 후에는 값이 바뀌지 않습니다(논문의 인간 평가자 간 일치도).", False),
    ]
    for t, bold in guide:
        ws.append([t]); ws.cell(row=ws.max_row, column=1).font = Font(name=FONT, bold=bold, size=12 if bold else 11)
        ws.cell(row=ws.max_row, column=1).alignment = WRAP
    ws.column_dimensions["A"].width = 130

    # ---------------- 정보단위_불일치 ----------------
    ws = wb.create_sheet("정보단위_불일치")
    rows = []
    for (p, u), ja in sorted(A["judgments"].items()):
        jb = B["judgments"][(p, u)]
        if ja["judgment"] == jb["judgment"] and ja["judgment"]:
            continue
        seg = ja["seg_id"]
        rows.append([p, seg, u, ja["importance"], ja["iu_text"], src.get((p, seg), ""),
                     A["segments"][(p, seg)]["text"],
                     ja["judgment"] or "(빈칸)", ja["evidence"], ja["memo"],
                     jb["judgment"] or "(빈칸)", jb["evidence"], jb["memo"], "", "", ""])
    header = ["perf_id", "seg_id", "iu_id", "중요도", "정보단위", "원문 구간", "학생 통역(구간)",
              "R1 판정", "R1 근거 인용", "R1 메모", "R2 판정", "R2 근거 인용", "R2 메모",
              "합의 판정", "합의 근거 인용", "합의 메모"]
    table(ws, header, rows, [9, 6, 6, 6, 28, 30, 45, 9, 30, 15, 9, 30, 15, 10, 30, 20], input_cols=(14, 15, 16))
    dropdown(ws, "N", CONTENT_LABELS, ws.max_row)
    n_iu = len(rows)

    # ---------------- 구간점수_불일치 ----------------
    ws = wb.create_sheet("구간점수_불일치")
    rows, fills = [], []
    for (p, s), va in sorted(A["segments"].items()):
        vb = B["segments"][(p, s)]
        c1, c2, e1, e2 = va["content"], vb["content"], va["expression"], vb["expression"]
        if c1 == c2 and e1 == e2 and c1 is not None:
            continue
        dc = abs(c1 - c2) if None not in (c1, c2) else None
        de = abs(e1 - e2) if None not in (e1, e2) else None
        rows.append([p, s, src.get((p, s), ""), va["text"] or "(통역 없음)",
                     c1 if c1 is not None else "(빈칸)", c2 if c2 is not None else "(빈칸)", dc if dc is not None else "",
                     e1 if e1 is not None else "(빈칸)", e2 if e2 is not None else "(빈칸)", de if de is not None else "",
                     c1 if c1 == c2 else "", e1 if e1 == e2 else "", ""])
        fills.append(PRIORITY if (dc or 0) >= 2 or (de or 0) >= 2 else None)
    header = ["perf_id", "seg_id", "원문 구간", "학생 통역", "R1 내용", "R2 내용", "내용 차이",
              "R1 표현", "R2 표현", "표현 차이", "합의 내용", "합의 표현", "합의 메모"]
    table(ws, header, rows, [9, 6, 35, 55, 7, 7, 6, 7, 7, 6, 8, 8, 25], input_cols=(11, 12, 13), fills=fills)
    for col in ("K", "L"):
        dv = DataValidation(type="whole", operator="between", formula1="1", formula2="4", allow_blank=True)
        ws.add_data_validation(dv); dv.add(f"{col}2:{col}{max(ws.max_row, 2)}")
    n_sc = len(rows)

    # ---------------- 표현오류_대조 ----------------
    ws = wb.create_sheet("표현오류_대조")
    rows, fills = [], []
    counts = {}
    for (p, s), va in sorted(A["segments"].items()):
        vb = B["segments"][(p, s)]
        pairs, only_a, only_b = match_errors(va["errors"], vb["errors"])
        items = [("pair", x, y) for x, y, _ in pairs] + [("a", x, None) for x in only_a] + [("b", None, y) for y in only_b]
        for kind, x, y in items:
            if kind == "pair":
                if x["type"] == y["type"] and x["severity"] == y["severity"]:
                    st, pre = "일치", ("채택", x["quote"], x["type"], x["severity"])
                elif x["type"] != y["type"]:
                    st = "유형 다름" + (" + 심각도 다름" if x["severity"] != y["severity"] else "")
                    pre = ("채택", x["quote"], "", "")
                else:
                    st, pre = "심각도 다름", ("채택", x["quote"], x["type"], "")
            elif kind == "a":
                st, pre = "R1만", ("", x["quote"], x["type"], x["severity"])
            else:
                st, pre = "R2만", ("", y["quote"], y["type"], y["severity"])
            counts[st] = counts.get(st, 0) + 1
            rows.append([p, s, va["text"], st,
                         x["quote"] if x else "", x["type"] if x else "", x["severity"] if x else "",
                         y["quote"] if y else "", y["type"] if y else "", y["severity"] if y else "",
                         *pre, ""])
            fills.append(AGREE if st == "일치" else None)
    header = ["perf_id", "seg_id", "학생 통역(구간)", "상태", "R1 인용", "R1 유형", "R1 심각도",
              "R2 인용", "R2 유형", "R2 심각도", "채택 여부", "합의 인용", "합의 유형", "합의 심각도", "합의 메모"]
    table(ws, header, rows, [9, 6, 50, 12, 28, 20, 7, 28, 20, 7, 8, 28, 22, 8, 20],
          input_cols=(11, 12, 13, 14, 15), fills=fills)
    last = ws.max_row
    dropdown(ws, "K", ["채택", "삭제"], last)
    dropdown(ws, "M", EXPRESSION_TYPES, last)
    dropdown(ws, "N", ["경미", "중대"], last)
    # 일치 행의 합의 칸은 회색으로 되돌려 '확인만' 하면 된다는 것을 보이게 합니다.
    for r in range(2, last + 1):
        if ws.cell(row=r, column=4).value == "일치":
            for c in range(11, 16):
                ws.cell(row=r, column=c).fill = AGREE

    # ---------------- 일치도_R1R2 ----------------
    ws = wb.create_sheet("일치도_R1R2")
    m = all_metrics(A, B, perfs)
    ci = bootstrap(A, B, perfs)
    es = error_stats(A, B, perfs)
    ws.append(["지표", "값", "95% 신뢰구간(학생 단위 부트스트랩)", "비고"])
    notes = {"정보단위 κ(5범주)": "472건 중 R1 빈칸 2건 제외", "표현 오류 F1": "인용이 절반 이상 겹치면 같은 오류로 짝지음, 내용-첨가 제외"}
    for k, v in m.items():
        lo, hi = ci.get(k, (float("nan"), float("nan")))
        ws.append([k, round(v, 3), f"{lo:.3f} – {hi:.3f}", notes.get(k, "")])
    ws.append([])
    ws.append(["표현 오류 세부", "", "", ""])
    for k, v in es.items():
        ws.append([k, round(v, 3) if isinstance(v, float) else v, "", ""])
    ws.append([])
    ws.append(["불일치 행렬 (행 R1, 열 R2)"] + CONTENT_LABELS + ["합계"])
    for r in confusion(A, B, perfs):
        ws.append(r)
    for row in ws.iter_rows():
        for c in row:
            c.font = Font(name=FONT, bold=(c.row == 1)); c.alignment = WRAP
    ws.column_dimensions["A"].width = 32; ws.column_dimensions["C"].width = 30; ws.column_dimensions["D"].width = 45

    wb.save(args.out)
    print(f"저장: {args.out}\n  정보단위 불일치 {n_iu}행, 구간점수 불일치 {n_sc}행, 표현오류 {len(rows)}행 {counts}")
    return m, ci


if __name__ == "__main__":
    main()
