# -*- coding: utf-8 -*-
"""
agreement.py
============
두 평가자(또는 평가자와 AI)의 평가 결과 사이 일치도를 계산합니다. 연구문제 1의 지표입니다.

지표 (3.5절)
------------
1. 정보단위 판정 : 다섯 범주 Cohen's κ, 단순 일치율, '정확 대 나머지' 이분 κ, 불일치 행렬
                   (전체 / 의례 제외 / 중요도별)
2. 구간 점수     : 내용·표현 각각 이차가중카파(QWK), ICC(2,1)
3. 표현 오류     : 같은 구간 안에서 인용이 겹치는 오류끼리 짝을 지은 뒤
                   F1 = 2×짝 수 / (A 오류 수 + B 오류 수), 정밀도·재현율(A 기준),
                   짝지어진 오류의 유형 κ·유형 일치율·대분류(문법/어휘) 일치율·심각도 일치율
                   ('내용-첨가'는 표현 오류가 아니므로 F1에서 빼고 따로 셉니다)
4. 신뢰구간      : 학생 단위 부트스트랩(학생 8명을 복원추출, 2,000회) 95% 구간

함수는 '평가 자료 두 개'를 받으므로, 나중에 AI–합의본, AI–R1 비교에도 그대로 씁니다.
"""

import random
import re
from collections import Counter
from difflib import SequenceMatcher

from load_ratings import CONTENT_LABELS, norm, strip_seg_prefix


# ---------------------------------------------------------------------------
# 1. 기본 통계 함수
# ---------------------------------------------------------------------------
def cohen_kappa(a: list, b: list, labels: list | None = None) -> float:
    """Cohen's κ = (관찰 일치율 − 우연 일치율) / (1 − 우연 일치율)."""
    n = len(a)
    if n == 0:
        return float("nan")
    labels = labels or sorted(set(a) | set(b))
    po = sum(x == y for x, y in zip(a, b)) / n
    ca, cb = Counter(a), Counter(b)
    pe = sum(ca[l] * cb[l] for l in labels) / (n * n)
    return float("nan") if pe == 1 else (po - pe) / (1 - pe)


def qwk(a: list[int], b: list[int], lo: int = 1, hi: int = 4) -> float:
    """이차가중카파: 점수 차이의 제곱에 비례해 불일치를 무겁게 셉니다."""
    n = len(a)
    if n == 0:
        return float("nan")
    k = hi - lo + 1
    w = [[(i - j) ** 2 / (k - 1) ** 2 for j in range(k)] for i in range(k)]
    obs = [[0] * k for _ in range(k)]
    for x, y in zip(a, b):
        obs[x - lo][y - lo] += 1
    ra = [sum(obs[i]) for i in range(k)]
    cb = [sum(obs[i][j] for i in range(k)) for j in range(k)]
    num = sum(w[i][j] * obs[i][j] for i in range(k) for j in range(k))
    den = sum(w[i][j] * ra[i] * cb[j] / n for i in range(k) for j in range(k))
    return float("nan") if den == 0 else 1 - num / den


def icc_2_1(a: list[float], b: list[float]) -> float:
    """
    ICC(2,1) (Shrout & Fleiss 1979): 이원 무선 효과, 절대 일치, 단일 평가자.
    행 = 구간(대상), 열 = 평가자(2명).
    """
    n, k = len(a), 2
    if n < 2:
        return float("nan")
    rows = list(zip(a, b))
    grand = sum(a + b) / (n * k)
    row_m = [(x + y) / 2 for x, y in rows]
    col_m = [sum(a) / n, sum(b) / n]
    ssr = k * sum((m - grand) ** 2 for m in row_m)
    ssc = n * sum((m - grand) ** 2 for m in col_m)
    sst = sum((v - grand) ** 2 for v in a + b)
    sse = sst - ssr - ssc
    msr, msc, mse = ssr / (n - 1), ssc / (k - 1), sse / ((n - 1) * (k - 1))
    den = msr + (k - 1) * mse + k * (msc - mse) / n
    return float("nan") if den == 0 else (msr - mse) / den


# ---------------------------------------------------------------------------
# 2. 표현 오류 짝짓기
# ---------------------------------------------------------------------------
def overlap(q1: str, q2: str) -> float:
    """
    두 인용이 같은 곳을 가리키는 정도(0~1).
    가장 긴 공통 부분 문자열의 길이 ÷ 짧은 쪽 길이. 한쪽이 다른 쪽을 포함하면 1.
    인용 글자가 조금 다르게 복사된 경우(ё/е, 오타 수정)도 잡기 위해 정규화한 글자로 비교합니다.
    """
    a, b = norm(strip_seg_prefix(q1)), norm(strip_seg_prefix(q2))
    if not a or not b:
        return 0.0
    m = SequenceMatcher(None, a, b, autojunk=False).find_longest_match(0, len(a), 0, len(b))
    return m.size / min(len(a), len(b))


MATCH_MIN = 0.5   # 이 값 이상 겹치면 같은 오류로 봄


def match_errors(errs_a: list[dict], errs_b: list[dict]) -> tuple[list, list, list]:
    """
    한 구간의 두 오류 목록을 짝짓습니다. 겹침이 큰 짝부터 차례로 묶는 탐욕적 방법.
    돌려주는 값: (짝 [(a, b, 겹침)], a에만 있는 오류, b에만 있는 오류)
    """
    cand = []
    for i, ea in enumerate(errs_a):
        for j, eb in enumerate(errs_b):
            s = overlap(ea["quote"], eb["quote"])
            if s >= MATCH_MIN:
                # 겹침이 같으면 유형이 같은 짝을 먼저 묶습니다.
                cand.append((s, ea["type"] == eb["type"], i, j))
    cand.sort(reverse=True)
    used_a, used_b, pairs = set(), set(), []
    for s, _, i, j in cand:
        if i in used_a or j in used_b:
            continue
        used_a.add(i); used_b.add(j)
        pairs.append((errs_a[i], errs_b[j], s))
    only_a = [e for i, e in enumerate(errs_a) if i not in used_a]
    only_b = [e for j, e in enumerate(errs_b) if j not in used_b]
    return pairs, only_a, only_b


def is_expr(e: dict) -> bool:
    return e["type"].startswith(("문법-", "어휘-"))


# ---------------------------------------------------------------------------
# 3. 지표 계산 (학생 목록을 받아서 계산 → 부트스트랩에서 학생을 바꿔 가며 다시 부름)
# ---------------------------------------------------------------------------
def iu_pairs(A: dict, B: dict, perfs: list, importance: set | None = None) -> tuple[list, list]:
    a, b = [], []
    for p in perfs:
        for (pp, u), ja in A["judgments"].items():
            if pp != p:
                continue
            jb = B["judgments"][(pp, u)]
            if importance and ja["importance"] not in importance:
                continue
            if ja["judgment"] in CONTENT_LABELS and jb["judgment"] in CONTENT_LABELS:
                a.append(ja["judgment"]); b.append(jb["judgment"])
    return a, b


def score_pairs(A: dict, B: dict, perfs: list, key: str) -> tuple[list, list]:
    a, b = [], []
    for p in perfs:
        for (pp, s), va in sorted(A["segments"].items()):
            if pp != p:
                continue
            x, y = va[key], B["segments"][(pp, s)][key]
            if x is not None and y is not None:
                a.append(x); b.append(y)
    return a, b


def error_stats(A: dict, B: dict, perfs: list) -> dict:
    n_a = n_b = 0
    pairs_all = []
    for p in perfs:
        for (pp, s), va in A["segments"].items():
            if pp != p:
                continue
            ea = [e for e in va["errors"] if is_expr(e)]
            eb = [e for e in B["segments"][(pp, s)]["errors"] if is_expr(e)]
            n_a += len(ea); n_b += len(eb)
            pairs, _, _ = match_errors(ea, eb)
            pairs_all += pairs
    m = len(pairs_all)
    ta = [x["type"] for x, _, _ in pairs_all]
    tb = [y["type"] for _, y, _ in pairs_all]
    sev = [(x["severity"], y["severity"]) for x, y, _ in pairs_all if x["severity"] and y["severity"]]
    return {
        "A 오류 수": n_a, "B 오류 수": n_b, "짝 수": m,
        "F1": 2 * m / (n_a + n_b) if n_a + n_b else float("nan"),
        "정밀도(B, A 기준)": m / n_b if n_b else float("nan"),
        "재현율(B, A 기준)": m / n_a if n_a else float("nan"),
        "유형 κ(짝)": cohen_kappa(ta, tb) if m else float("nan"),
        "유형 일치율(짝)": sum(x == y for x, y in zip(ta, tb)) / m if m else float("nan"),
        "대분류 일치율(짝)": sum(x.split("-")[0] == y.split("-")[0] for x, y in zip(ta, tb)) / m if m else float("nan"),
        "심각도 일치율(짝)": sum(x == y for x, y in sev) / len(sev) if sev else float("nan"),
    }


def all_metrics(A: dict, B: dict, perfs: list) -> dict:
    out = {}
    a, b = iu_pairs(A, B, perfs)
    out["정보단위 κ(5범주)"] = cohen_kappa(a, b, CONTENT_LABELS)
    out["정보단위 일치율"] = sum(x == y for x, y in zip(a, b)) / len(a) if a else float("nan")
    out["정보단위 이분 κ(정확 대 나머지)"] = cohen_kappa([x == "정확" for x in a], [y == "정확" for y in b])
    a2, b2 = iu_pairs(A, B, perfs, {"핵심", "부차"})
    out["정보단위 κ(의례 제외)"] = cohen_kappa(a2, b2, CONTENT_LABELS)
    for key, name in [("content", "내용"), ("expression", "표현")]:
        x, y = score_pairs(A, B, perfs, key)
        out[f"구간 {name} QWK"] = qwk(x, y)
        out[f"구간 {name} ICC(2,1)"] = icc_2_1(x, y)
    es = error_stats(A, B, perfs)
    out["표현 오류 F1"] = es["F1"]
    out["표현 오류 유형 κ(짝)"] = es["유형 κ(짝)"]
    return out


def bootstrap(A: dict, B: dict, perfs: list, reps: int = 2000, seed: int = 1) -> dict:
    """학생 단위 부트스트랩: 학생 8명을 복원추출해 지표를 다시 계산하고 2.5%, 97.5% 값을 구간으로 씁니다."""
    rng = random.Random(seed)
    vals = {}
    for _ in range(reps):
        sample = [rng.choice(perfs) for _ in perfs]
        # 같은 학생이 두 번 뽑히면 두 번 세야 하므로, 학생별로 계산한 목록을 이어 붙이는 방식으로 처리
        m = all_metrics_multi(A, B, sample)
        for k, v in m.items():
            if v == v:   # nan 제외
                vals.setdefault(k, []).append(v)
    ci = {}
    for k, v in vals.items():
        v.sort()
        ci[k] = (v[int(0.025 * len(v))], v[int(0.975 * len(v)) - 1])
    return ci


def all_metrics_multi(A: dict, B: dict, sample: list) -> dict:
    """중복 뽑힌 학생도 반영하는 all_metrics (부트스트랩용)."""
    out = {}
    a, b, a2, b2 = [], [], [], []
    xs = {"content": ([], []), "expression": ([], [])}
    n_a = n_b = 0
    pairs_all = []
    for p in sample:
        x, y = iu_pairs(A, B, [p]); a += x; b += y
        x, y = iu_pairs(A, B, [p], {"핵심", "부차"}); a2 += x; b2 += y
        for key in xs:
            x, y = score_pairs(A, B, [p], key); xs[key][0].extend(x); xs[key][1].extend(y)
        es_pairs = []
        for (pp, s), va in A["segments"].items():
            if pp != p:
                continue
            ea = [e for e in va["errors"] if is_expr(e)]
            eb = [e for e in B["segments"][(pp, s)]["errors"] if is_expr(e)]
            n_a += len(ea); n_b += len(eb)
            pr, _, _ = match_errors(ea, eb); es_pairs += pr
        pairs_all += es_pairs
    out["정보단위 κ(5범주)"] = cohen_kappa(a, b, CONTENT_LABELS)
    out["정보단위 일치율"] = sum(x == y for x, y in zip(a, b)) / len(a) if a else float("nan")
    out["정보단위 이분 κ(정확 대 나머지)"] = cohen_kappa([x == "정확" for x in a], [y == "정확" for y in b])
    out["정보단위 κ(의례 제외)"] = cohen_kappa(a2, b2, CONTENT_LABELS)
    for key, name in [("content", "내용"), ("expression", "표현")]:
        out[f"구간 {name} QWK"] = qwk(*xs[key])
        out[f"구간 {name} ICC(2,1)"] = icc_2_1(*xs[key])
    m = len(pairs_all)
    out["표현 오류 F1"] = 2 * m / (n_a + n_b) if n_a + n_b else float("nan")
    ta = [x["type"] for x, _, _ in pairs_all]; tb = [y["type"] for _, y, _ in pairs_all]
    out["표현 오류 유형 κ(짝)"] = cohen_kappa(ta, tb) if m else float("nan")
    return out


def confusion(A: dict, B: dict, perfs: list) -> list[list]:
    """불일치 행렬: 행 = A 판정, 열 = B 판정."""
    a, b = iu_pairs(A, B, perfs)
    c = Counter(zip(a, b))
    return [[l] + [c[(l, m)] for m in CONTENT_LABELS] + [sum(c[(l, m)] for m in CONTENT_LABELS)] for l in CONTENT_LABELS]
