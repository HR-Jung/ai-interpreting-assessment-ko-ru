# -*- coding: utf-8 -*-
"""
analyze.py
==========
국내 논문의 연구문제 1~3 분석표를 한 엑셀 파일로 만듭니다.

입력: R1·R2 평가지, 합의 작업지(채운 것), AI 결과 폴더, 정제 자료 폴더(정보단위·전사)
출력: 분석결과_T01.xlsx
  표1_일치도        연구문제 1: R1–R2(기준선)와 AI–인간(합의본·R1·R2)의 일치도. AI는 회차별·다수결
  표2_신뢰구간      연구문제 1: 다수결 AI–합의본, R1–R2의 95% 부트스트랩 신뢰구간
  표3_반복안정성    연구문제 2: 같은 모델 3회 실행 간 일치도
  표4_엄격성        연구문제 2: 학생별 지표의 평균 차이(AI − 합의본)와 Spearman 순위상관
  표4b_학생별지표   표4의 원자료
  표5_불일치행렬    연구문제 3: 합의본 × AI 다수결
  표6_중요도별      연구문제 3: 중요도·합의 판정별 불일치율
  표7_오류유형별    연구문제 3: AI만 찾은 오류 / 인간만 찾은 오류의 유형 분포
  표8_모델공통      연구문제 3: 두 모델이 함께 틀린 정보단위
  코딩_정보단위_GPT 연구문제 3 질적 분석용: GPT 다수결과 합의본이 다른 정보단위 + 자동 분류 후보 + 빈 '원인 분류' 칸
  코딩_표현오류_GPT 같은 용도: GPT만/인간만 찾은 표현 오류
"""

import argparse
import csv
from collections import Counter
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from scipy.stats import spearmanr

from agreement import (CONTENT_LABELS, all_metrics, all_metrics_multi, bootstrap, cohen_kappa, error_stats,
                       iu_pairs, is_expr, match_errors, overlap, score_pairs)
from ai_data import load_ai, majority
from build_consensus import build
from load_ratings import load

NAN = float("nan")


# ---------------------------------------------------------------------------
# 보조 통계
# ---------------------------------------------------------------------------
def fleiss_kappa(ratings: list[list[str]], labels: list[str]) -> float:
    """여러 평가(여기서는 3회 실행)의 Fleiss' κ. ratings = 대상마다 [회차1, 회차2, 회차3]."""
    n = len(ratings[0]); N = len(ratings)
    p_j = Counter(); P_i = []
    for r in ratings:
        c = Counter(r)
        for l in labels:
            p_j[l] += c[l]
        P_i.append((sum(v * v for v in c.values()) - n) / (n * (n - 1)))
    P_bar = sum(P_i) / N
    pe = sum((p_j[l] / (N * n)) ** 2 for l in labels)
    return NAN if pe == 1 else (P_bar - pe) / (1 - pe)


def icc_2_1_k(mat: list[list[float]]) -> float:
    """ICC(2,1), 평가자 k명(열) 일반형. mat = 대상마다 [평가1, …, 평가k]."""
    n, k = len(mat), len(mat[0])
    grand = sum(map(sum, mat)) / (n * k)
    rm = [sum(r) / k for r in mat]; cm = [sum(mat[i][j] for i in range(n)) / n for j in range(k)]
    ssr = k * sum((m - grand) ** 2 for m in rm); ssc = n * sum((m - grand) ** 2 for m in cm)
    sst = sum((v - grand) ** 2 for r in mat for v in r); sse = sst - ssr - ssc
    msr, msc, mse = ssr / (n - 1), ssc / (k - 1), sse / ((n - 1) * (k - 1))
    den = msr + (k - 1) * mse + k * (msc - mse) / n
    return NAN if den == 0 else (msr - mse) / den


def student_metrics(D: dict, words: dict) -> dict:
    """학생별 지표(평가지 요약 시트와 같은 계산)."""
    out = {}
    perfs = sorted({p for p, _ in D["segments"]})
    for p in perfs:
        js = [v for (pp, _), v in D["judgments"].items() if pp == p and v["judgment"] in CONTENT_LABELS]
        core = [v for v in js if v["importance"] == "핵심"]
        c = Counter(v["judgment"] for v in js)
        errs = [e for (pp, _), v in D["segments"].items() if pp == p for e in v["errors"] if is_expr(e)]
        cs = [v["content"] for (pp, _), v in D["segments"].items() if pp == p and v["content"] is not None]
        es = [v["expression"] for (pp, _), v in D["segments"].items() if pp == p and v["expression"] is not None]
        out[p] = {
            "내용 정확률": c["정확"] / len(js),
            "가중 전달률": (c["정확"] + 0.5 * c["부분 전달"]) / len(js),
            "핵심 단위 정확률": sum(v["judgment"] == "정확" for v in core) / len(core),
            "100단어당 표현 오류": len(errs) / words[p] * 100,
            "중대 오류 비율": (sum(e["severity"] == "중대" for e in errs) / len(errs)) if errs else 0.0,
            "구간 내용 점수 평균": sum(cs) / len(cs),
            "구간 표현 점수 평균": sum(es) / len(es),
        }
    return out


def fmt(v, nd=3):
    return "" if v is None or v != v else round(v, nd)


# ---------------------------------------------------------------------------
# 엑셀 쓰기
# ---------------------------------------------------------------------------
HEAD = PatternFill("solid", fgColor="D9D9D9")
INPUT = PatternFill("solid", fgColor="FFF2CC")


def sheet(wb, name, header, rows, widths=None, note=None, input_cols=()):
    ws = wb.create_sheet(name)
    if note:
        ws.append([note]); ws["A1"].font = Font(italic=True); ws.append([])
    ws.append(header)
    hr = ws.max_row
    for c in ws[hr]:
        c.font = Font(bold=True); c.fill = HEAD; c.alignment = Alignment(wrap_text=True, vertical="top")
    for r in rows:
        ws.append(r)
        for c in ws[ws.max_row]:
            c.alignment = Alignment(wrap_text=True, vertical="top")
            if c.column in input_cols:
                c.fill = INPUT
    for k, w in enumerate(widths or [], start=1):
        ws.column_dimensions[get_column_letter(k)].width = w
    ws.freeze_panes = ws.cell(row=hr + 1, column=1)
    return ws


METRIC_COLS = ["정보단위 κ(5범주)", "정보단위 일치율", "정보단위 이분 κ(정확 대 나머지)", "정보단위 κ(의례 제외)",
               "구간 내용 QWK", "구간 내용 ICC(2,1)", "구간 표현 QWK", "구간 표현 ICC(2,1)"]
ERR_COLS = ["F1", "정밀도(B, A 기준)", "재현율(B, A 기준)", "유형 κ(짝)", "대분류 일치율(짝)", "심각도 일치율(짝)"]


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--r1", required=True); ap.add_argument("--r2", required=True); ap.add_argument("--sheet", required=True)
    ap.add_argument("--ai", required=True); ap.add_argument("--clean", required=True); ap.add_argument("--out", required=True)
    ap.add_argument("--reps", type=int, default=1000)
    a = ap.parse_args()

    R1, R2 = load(Path(a.r1)), load(Path(a.r2))
    C, pending = build(Path(a.r1), Path(a.r2), Path(a.sheet))
    ai = load_ai(Path(a.ai), Path(a.clean))
    models = sorted(ai)
    maj = {m: majority(ai[m]) for m in models}
    perfs = sorted({p for p, _ in C["segments"]})
    words = Counter()
    for r in csv.DictReader(open(Path(a.clean) / "T01_구간정렬.csv", encoding="utf-8-sig")):
        words[r["perf_id"]] += int(r["n_words"])
    short = {m: ("GPT" if m.startswith("gpt") else "Gemini") for m in models}

    wb = Workbook(); wb.remove(wb.active)

    # ---- 표1 일치도 ----
    rows = []

    def add(label_a, A, label_b, B):
        m = all_metrics(A, B, perfs); es = error_stats(A, B, perfs)
        rows.append([label_a, label_b] + [fmt(m[k]) for k in METRIC_COLS] + [fmt(es[k]) for k in ERR_COLS]
                    + [es["A 오류 수"], es["B 오류 수"], es["짝 수"]])
    add("R1", R1, "R2", R2)
    for m in models:
        for ref_name, ref in [("합의본", C), ("R1", R1), ("R2", R2)]:
            for k in sorted(ai[m]):
                add(ref_name, ref, f"{short[m]} {k}회", ai[m][k])
            add(ref_name, ref, f"{short[m]} 다수결", maj[m][0])
    header = ["기준(A)", "비교(B)"] + METRIC_COLS + ["오류 " + c for c in ERR_COLS] + ["A 오류 수", "B 오류 수", "짝 수"]
    sheet(wb, "표1_일치도", header, rows, [9, 14] + [10] * 17,
          note="연구문제 1. 첫 행(R1–R2)이 인간 평가자 간 기준선. 표현 오류의 정밀도·재현율은 A(인간)를 기준으로 B(AI)를 본 값. 짝은 같은 구간에서 인용이 절반 이상 겹치는 오류.")

    # ---- 표2 신뢰구간 ----
    rows = []
    pairs = [("R1–R2", R1, R2)] + [(f"합의본–{short[m]} 다수결", C, maj[m][0]) for m in models]
    for name, A, B in pairs:
        point = all_metrics(A, B, perfs); ci = bootstrap(A, B, perfs, reps=a.reps)
        for k, v in point.items():
            lo, hi = ci.get(k, (NAN, NAN))
            rows.append([name, k, fmt(v), f"{lo:.3f} – {hi:.3f}" if lo == lo else ""])
    sheet(wb, "표2_신뢰구간", ["비교", "지표", "값", "95% 신뢰구간"], rows, [24, 32, 8, 16],
          note=f"학생 단위 부트스트랩(학생 8명 복원추출, {a.reps}회).")

    # ---- 표3 반복 안정성 ----
    rows = []
    for m in models:
        runs = ai[m]; ks = sorted(runs)
        keys = sorted(runs[ks[0]]["judgments"])
        rat = [[runs[k]["judgments"][key]["judgment"] for k in ks] for key in keys]
        same = sum(len(set(r)) == 1 for r in rat) / len(rat)
        fk = fleiss_kappa(rat, CONTENT_LABELS)
        segs = sorted(runs[ks[0]]["segments"])
        out = [short[m], fmt(fk), fmt(same)]
        for sk in ("content", "expression"):
            mat = [[runs[k]["segments"][s][sk] for k in ks] for s in segs]
            mat = [r for r in mat if all(isinstance(v, int) for v in r)]
            out.append(fmt(icc_2_1_k(mat)))
        f1s = []
        for i in range(len(ks)):
            for j in range(i + 1, len(ks)):
                f1s.append(error_stats(runs[ks[i]], runs[ks[j]], perfs)["F1"])
        out += [fmt(sum(f1s) / len(f1s)), f"{min(f1s):.3f} – {max(f1s):.3f}",
                " / ".join(str(sum(len(v["errors"]) for v in runs[k]["segments"].values() if True)) for k in ks),
                maj[m][1]["판정 3회 모두 다름"]]
        rows.append(out)
    base = all_metrics(R1, R2, perfs); bes = error_stats(R1, R2, perfs)
    rows.append(["(참고) R1–R2", fmt(base["정보단위 κ(5범주)"]), fmt(base["정보단위 일치율"]),
                 fmt(base["구간 내용 ICC(2,1)"]), fmt(base["구간 표현 ICC(2,1)"]), fmt(bes["F1"]), "", "", ""])
    sheet(wb, "표3_반복안정성", ["모델", "정보단위 Fleiss κ(3회)", "3회 판정 모두 같은 비율", "구간 내용 ICC(2,1)(3회)",
                             "구간 표현 ICC(2,1)(3회)", "회차 간 오류 F1 평균", "회차 간 오류 F1 범위", "회차별 오류 수(전체, 첨가 포함)",
                             "판정 3회 모두 다른 단위 수"], rows, [14, 12, 12, 12, 12, 12, 14, 18, 12],
          note="연구문제 2(안정성). 같은 모델·같은 프롬프트로 3회 독립 호출. 마지막 행은 인간 평가자 2명의 값(비교용, R1–R2는 2명이므로 Cohen κ·ICC).")

    # ---- 표4 엄격성 ----
    sm = {"합의본": student_metrics(C, words), "R1": student_metrics(R1, words), "R2": student_metrics(R2, words)}
    for m in models:
        sm[f"{short[m]} 다수결"] = student_metrics(maj[m][0], words)
    keys = list(next(iter(sm["합의본"].values())).keys())
    rows = []
    for who in [w for w in sm if w != "합의본"]:
        for k in keys:
            h = [sm["합의본"][p][k] for p in perfs]; x = [sm[who][p][k] for p in perfs]
            d = sum(xi - hi for xi, hi in zip(x, h)) / len(perfs)
            rho = spearmanr(h, x).statistic if len(set(x)) > 1 and len(set(h)) > 1 else NAN
            rows.append([who, k, fmt(sum(h) / len(h)), fmt(sum(x) / len(x)), fmt(d), fmt(rho)])
    sheet(wb, "표4_엄격성", ["비교 대상", "학생별 지표", "합의본 평균", "비교 대상 평균", "평균 차이(비교 − 합의본)", "Spearman ρ(학생 8명)"],
          rows, [14, 22, 12, 12, 16, 14],
          note="연구문제 2(엄격성). 차이가 음수면 내용 지표·점수는 더 엄격(낮게), 오류 수는 양수면 더 엄격(많이 찾음). 단어 수는 자기수정 전후 발화를 모두 센 값. 학생 8명이라 ρ는 기술적으로만 해석.")
    rows = []
    for who in sm:
        for p in perfs:
            rows.append([who, p] + [fmt(sm[who][p][k]) for k in keys])
    sheet(wb, "표4b_학생별지표", ["평가", "학생"] + keys, rows, [14, 10] + [12] * len(keys))

    # ---- 표5 불일치 행렬 ----
    rows = []
    for m in models:
        h, x = iu_pairs(C, maj[m][0], perfs)
        cnt = Counter(zip(h, x))
        rows.append([f"합의본(행) × {short[m]} 다수결(열)"] + CONTENT_LABELS + ["합계", "재현율(이 판정을 AI도 같은 판정)"])
        for l in CONTENT_LABELS:
            tot = sum(cnt[(l, k)] for k in CONTENT_LABELS)
            rows.append([l] + [cnt[(l, k)] for k in CONTENT_LABELS] + [tot, fmt(cnt[(l, l)] / tot if tot else NAN)])
        rows.append(["합계"] + [sum(cnt[(k, l)] for k in CONTENT_LABELS) for l in CONTENT_LABELS] + [len(h), ""])
        rows.append([])
    sheet(wb, "표5_불일치행렬", ["", "", "", "", "", "", "", ""], rows, [32, 10, 10, 10, 10, 10, 8, 16],
          note="연구문제 3. 행 = 합의본 판정, 열 = AI 다수결 판정.")

    # ---- 표6 중요도별·판정별 불일치율 ----
    rows = []
    for m in models:
        for imp in ["핵심", "부차", "의례", "전체"]:
            sel = None if imp == "전체" else {imp}
            h, x = iu_pairs(C, maj[m][0], perfs, sel)
            dis = sum(i != j for i, j in zip(h, x))
            rows.append([short[m], imp, len(h), dis, fmt(dis / len(h)), fmt(cohen_kappa(h, x, CONTENT_LABELS))])
        h0, x0 = iu_pairs(R1, R2, perfs)
    for imp in ["핵심", "부차", "의례", "전체"]:
        sel = None if imp == "전체" else {imp}
        h, x = iu_pairs(R1, R2, perfs, sel); dis = sum(i != j for i, j in zip(h, x))
        rows.append(["(참고) R1–R2", imp, len(h), dis, fmt(dis / len(h)), fmt(cohen_kappa(h, x, CONTENT_LABELS))])
    sheet(wb, "표6_중요도별", ["비교", "중요도", "단위 수", "불일치 수", "불일치율", "κ"], rows, [14, 8, 8, 8, 8, 8],
          note="연구문제 3. AI 다수결과 합의본의 불일치를 정보단위 중요도별로 나눈 값.")

    # ---- 표7 오류 유형별 ----
    rows = []
    for m in models:
        ai_only, hu_only, matched = Counter(), Counter(), Counter()
        type_conf = Counter()
        for key, hv in C["segments"].items():
            he = [e for e in hv["errors"] if is_expr(e)]
            xe = [e for e in maj[m][0]["segments"][key]["errors"] if is_expr(e)]
            pr, oh, ox = match_errors(he, xe)
            for e in oh: hu_only[e["type"]] += 1
            for e in ox: ai_only[e["type"]] += 1
            for x, y, _ in pr:
                matched[x["type"]] += 1; type_conf[(x["type"], y["type"])] += 1
        types = sorted(set(ai_only) | set(hu_only) | set(matched))
        for t in types:
            n_h = matched[t] + hu_only[t]
            rows.append([short[m], t, n_h, matched[t], hu_only[t], fmt(matched[t] / n_h if n_h else NAN), ai_only[t],
                         type_conf[(t, t)]])
        rows.append([])
    sheet(wb, "표7_오류유형별", ["모델", "오류 유형", "합의본 오류 수", "AI도 찾음(짝)", "인간만 찾음(AI 놓침)", "유형별 재현율",
                              "AI만 찾음(유형은 AI 판정)", "짝 중 유형까지 같음"], rows, [10, 30, 10, 10, 12, 10, 14, 10],
          note="연구문제 3. 합의본 기준, AI 다수결 오류. '내용-첨가' 제외.")

    # ---- 표8 모델 공통 ----
    rows = []
    if len(models) == 2:
        mA, mB = models
        keys = sorted(C["judgments"])
        dA = {k for k in keys if maj[mA][0]["judgments"][k]["judgment"] != C["judgments"][k]["judgment"]}
        dB = {k for k in keys if maj[mB][0]["judgments"][k]["judgment"] != C["judgments"][k]["judgment"]}
        both = dA & dB
        same_wrong = {k for k in both if maj[mA][0]["judgments"][k]["judgment"] == maj[mB][0]["judgments"][k]["judgment"]}
        rows = [[f"{short[mA]}만 불일치", len(dA - dB)], [f"{short[mB]}만 불일치", len(dB - dA)],
                ["두 모델 모두 불일치", len(both)], ["  그중 두 모델이 같은 판정", len(same_wrong)],
                [f"두 모델 공통 불일치 / {short[mA]} 불일치", fmt(len(both) / len(dA) if dA else NAN)],
                [f"두 모델 공통 불일치 / {short[mB]} 불일치", fmt(len(both) / len(dB) if dB else NAN)],
                ["두 모델 모두 불일치한 단위가 R1–R2 불일치 단위이기도 한 수",
                 sum(1 for k in both if R1["judgments"][k]["judgment"] != R2["judgments"][k]["judgment"])]]
    sheet(wb, "표8_모델공통", ["항목", "값"], rows, [52, 10],
          note="연구문제 3. 두 모델이 같은 정보단위에서 함께 틀리면 과제·지침이 어려운 지점, 한 모델만 틀리면 모델 특성으로 해석.")

    # ---- 코딩용: 정보단위 (GPT) ----
    gpt = next((m for m in models if m.startswith("gpt")), models[0])
    oth = [m for m in models if m != gpt]
    src = {}
    for r in csv.DictReader(open(Path(a.clean) / "T01_원문정본_문장.csv", encoding="utf-8-sig")):
        src[r["seg_id"]] = (src.get(r["seg_id"], "") + " " + r["text"]).strip()
    rows = []
    for k in sorted(C["judgments"]):
        h = C["judgments"][k]; x = maj[gpt][0]["judgments"][k]
        if h["judgment"] == x["judgment"]:
            continue
        hj, xj = h["judgment"], x["judgment"]
        if xj == "누락" and hj != "누락":
            tag = "AI 누락 / 인간은 대응 찾음"
        elif hj == "누락" and xj != "누락":
            tag = "인간 누락 / AI는 대응을 제시"
        elif h["evidence"] and x["evidence"] and overlap(h["evidence"], x["evidence"]) >= 0.5:
            tag = "같은 구절, 다른 판정"
        else:
            tag = "다른 구절을 근거로"
        p, seg = k[0], h["seg_id"]
        rows.append([p, seg, k[1], h["importance"], h["iu_text"], src.get(seg, ""), C["segments"][(p, seg)]["text"],
                     hj, h["evidence"], h.get("memo", ""), xj, x["evidence"], x.get("memo", ""), "/".join(x["votes"]),
                     maj[oth[0]][0]["judgments"][k]["judgment"] if oth else "", f"{hj}→{xj}", tag, "", ""])
    sheet(wb, "코딩_정보단위_GPT",
          ["perf_id", "seg_id", "iu_id", "중요도", "정보단위", "원문 구간", "학생 통역(구간)", "합의 판정", "합의 근거", "합의 메모",
           "GPT 판정(다수결)", "GPT 근거", "GPT 메모", "GPT 3회 판정", "Gemini 판정(참고)", "판정 방향", "자동 분류(후보)",
           "원인 분류(연구자)", "메모"],
          rows, [9, 6, 6, 6, 26, 28, 40, 9, 26, 14, 9, 26, 22, 18, 9, 14, 20, 20, 20], input_cols=(18, 19),
          note="연구문제 3 질적 분석용. '자동 분류'는 근거 인용의 겹침과 판정 방향으로 붙인 후보이며, 최종 분류는 두 연구자가 '원인 분류'에 적습니다.")
    n_code_iu = len(rows)

    # ---- 코딩용: 표현 오류 (GPT) ----
    rows = []
    for key in sorted(C["segments"]):
        he = [e for e in C["segments"][key]["errors"] if is_expr(e)]
        xe = [e for e in maj[gpt][0]["segments"][key]["errors"] if is_expr(e)]
        pr, oh, ox = match_errors(he, xe)
        for e in oh:
            rows.append([key[0], key[1], C["segments"][key]["text"], "인간만(AI 놓침)", e["quote"], e["type"], e["severity"], "", "", "", "", ""])
        for e in ox:
            rows.append([key[0], key[1], C["segments"][key]["text"], "AI만", "", "", "", e["quote"], e["type"], e["severity"], "", ""])
        for x, y, _ in pr:
            if x["type"] != y["type"]:
                rows.append([key[0], key[1], C["segments"][key]["text"], "같은 오류, 유형 다름", x["quote"], x["type"], x["severity"],
                             y["quote"], y["type"], y["severity"], "", ""])
    sheet(wb, "코딩_표현오류_GPT", ["perf_id", "seg_id", "학생 통역(구간)", "상태", "합의 인용", "합의 유형", "합의 심각도",
                                "GPT 인용", "GPT 유형", "GPT 심각도", "원인 분류(연구자)", "메모"],
          rows, [9, 6, 45, 14, 26, 22, 7, 26, 22, 7, 20, 20], input_cols=(11, 12),
          note="연구문제 3 질적 분석용(표현 오류). 시간이 부족하면 정보단위 코딩만 하고 이 시트는 빈도(표7)만 보고해도 됩니다.")

    # ---- 미결·설정 ----
    rows = [[*r] for r in pending] or [["없음", "", "", ""]]
    sheet(wb, "미결_설정", ["구분", "perf_id", "위치", "내용"], rows + [[], ["설정", "다수결", "판정 2회 이상 / 점수 중앙값 / 오류는 2회 이상 나온 것", ""],
                                                                   ["설정", "오류 짝짓기", "같은 구간, 인용 겹침 ≥ 0.5", ""],
                                                                   ["설정", "미결 처리", "미결 구간 점수·오류는 분석에서 제외", ""]],
          [10, 12, 30, 60], note="합의 작업지에서 결정되지 않은 항목. 결정하면 다시 실행합니다.")

    wb.save(a.out)
    print("저장:", a.out, "| 코딩 정보단위", n_code_iu, "행, 코딩 표현오류", len(rows), "행")


if __name__ == "__main__":
    main()
