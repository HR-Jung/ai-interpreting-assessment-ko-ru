# -*- coding: utf-8 -*-
"""
ai_data.py
==========
AI 채택본(run<k>.json)을 인간 평가 자료와 같은 모양(load_ratings.load()의 결과)으로 바꾸고,
세 회차를 하나로 모은 '다수결' 자료도 만듭니다.

다수결 규칙 (논문 3.5절에 적을 내용)
  - 정보단위 판정 : 세 회차 중 두 번 이상 나온 판정. 세 회차가 모두 다르면 1회차 판정(건수 보고)
  - 구간 점수     : 세 회차의 중앙값(순서 척도이므로 평균 대신 중앙값)
  - 표현 오류     : 같은 구간에서 인용이 절반 이상 겹치는 오류를 회차를 넘어 한 덩어리로 묶고,
                    두 회차 이상에서 나온 덩어리만 다수결 오류로 채택. 유형·심각도는 덩어리 안의 최빈값
"""

import csv
import glob
import json
from collections import Counter
from pathlib import Path

from agreement import overlap, MATCH_MIN


def load_ai(ai_dir: Path, clean_dir: Path, task: str = "T01") -> dict:
    """{model: {run: data}} 를 돌려줍니다. data는 load_ratings.load()와 같은 모양."""
    ius = {u["iu_id"]: u for u in csv.DictReader(open(Path(clean_dir) / f"{task}_정보단위_확정.csv", encoding="utf-8-sig"))}
    aligned = list(csv.DictReader(open(Path(clean_dir) / f"{task}_구간정렬.csv", encoding="utf-8-sig")))
    text = {(a["perf_id"], a["seg_id"]): a["target_text"] for a in aligned}
    out = {}
    for f in sorted(glob.glob(str(Path(ai_dir) / "*" / "*" / "run[0-9].json"))):
        rec = json.loads(Path(f).read_text(encoding="utf-8"))
        m, k, p, parsed = rec["model"], rec["run"], rec["perf_id"], rec["parsed"]
        d = out.setdefault(m, {}).setdefault(k, {"segments": {}, "judgments": {}})
        for s in parsed["segment_scores"]:
            d["segments"][(p, s["seg_id"])] = {"content": s.get("content"), "expression": s.get("expression"),
                                               "text": text.get((p, s["seg_id"]), ""), "errors": [], "memo": ""}
        for i, e in enumerate(parsed.get("expression_errors", [])):
            key = (p, e.get("seg_id"))
            if key in d["segments"]:
                d["segments"][key]["errors"].append({"quote": e.get("quote") or "", "type": e.get("type") or "",
                                                     "severity": e.get("severity") or "", "slot": i + 1})
        for u in parsed["iu_judgments"]:
            meta = ius[u["iu_id"]]
            d["judgments"][(p, u["iu_id"])] = {"seg_id": meta["seg_id"], "importance": meta["importance"],
                                               "iu_text": meta["iu_text"], "judgment": u.get("judgment", ""),
                                               "evidence": u.get("evidence") or "", "memo": u.get("note") or ""}
    return out


def majority(runs: dict) -> tuple[dict, dict]:
    """세 회차 자료를 다수결 자료 하나로 모읍니다. (자료, 통계) 반환."""
    ks = sorted(runs)
    first = runs[ks[0]]
    maj = {"segments": {}, "judgments": {}}
    stats = {"판정 3회 모두 다름": 0, "판정 3회 모두 같음": 0}
    for key, j1 in first["judgments"].items():
        votes = [runs[k]["judgments"][key]["judgment"] for k in ks]
        c = Counter(votes).most_common()
        if c[0][1] >= 2:
            label = c[0][0]
        else:
            label = votes[0]; stats["판정 3회 모두 다름"] += 1
        stats["판정 3회 모두 같음"] += len(set(votes)) == 1
        # 근거 인용: 다수결 판정을 낸 첫 회차의 인용
        src = next(k for k in ks if runs[k]["judgments"][key]["judgment"] == label)
        rec = dict(runs[src]["judgments"][key]); rec["judgment"] = label; rec["votes"] = votes
        maj["judgments"][key] = rec
    n_err_clusters = 0
    for key, s1 in first["segments"].items():
        rec = {"text": s1["text"], "memo": "", "errors": []}
        for sk in ("content", "expression"):
            vals = sorted(v for v in (runs[k]["segments"][key][sk] for k in ks) if isinstance(v, int))
            rec[sk] = vals[len(vals) // 2] if vals else None
        # 오류 덩어리 만들기 (union-find)
        items = [(k, e) for k in ks for e in runs[k]["segments"][key]["errors"]]
        parent = list(range(len(items)))

        def find(i):
            while parent[i] != i:
                parent[i] = parent[parent[i]]; i = parent[i]
            return i
        for i in range(len(items)):
            for j in range(i + 1, len(items)):
                if items[i][0] != items[j][0] and overlap(items[i][1]["quote"], items[j][1]["quote"]) >= MATCH_MIN:
                    parent[find(i)] = find(j)
        groups = {}
        for i in range(len(items)):
            groups.setdefault(find(i), []).append(items[i])
        for g in groups.values():
            if len({k for k, _ in g}) >= 2:
                n_err_clusters += 1
                g.sort(key=lambda x: x[0])
                t = Counter(e["type"] for _, e in g).most_common(1)[0][0]
                sv = Counter(e["severity"] for _, e in g if e["type"] == t).most_common(1)[0][0]
                rec["errors"].append({"quote": g[0][1]["quote"], "type": t, "severity": sv, "slot": len(rec["errors"]) + 1})
        maj["segments"][key] = rec
    stats["다수결 오류 수"] = n_err_clusters
    return maj, stats
