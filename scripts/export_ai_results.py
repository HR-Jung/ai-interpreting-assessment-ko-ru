# -*- coding: utf-8 -*-
"""
export_ai_results.py
====================
run_ai_eval.py 가 저장한 채택본(run<k>.json)을 모아, 인간 평가지와 같은 모양의 표 세 개로 만듭니다.
나중에 인간 평가자의 시트와 나란히 놓고 일치도를 계산하기 위한 것입니다.

만드는 파일 (모두 <out> 폴더)
  ai_내용판정.csv  : model, run, perf_id, iu_id, judgment, evidence, note, flag
  ai_구간점수.csv  : model, run, perf_id, seg_id, content, expression, flag
  ai_표현오류.csv  : model, run, perf_id, seg_id, quote, type, severity, correction, flag
  ai_요약.csv      : model, run, perf_id 별 판정 분포·오류 수·점수 평균 (요약 시트와 같은 지표)

실행: python export_ai_results.py --ai out3/04_ai --out out3/05_tables
"""

import argparse
import csv
import json
from collections import Counter
from pathlib import Path


def main() -> None:
    ap = argparse.ArgumentParser()
    ap.add_argument("--ai", required=True, help="run_ai_eval.py 의 --out 폴더")
    ap.add_argument("--out", required=True)
    args = ap.parse_args()
    out = Path(args.out)
    out.mkdir(parents=True, exist_ok=True)

    judg, scores, errors, summary = [], [], [], []
    for path in sorted(Path(args.ai).glob("*/*/run[0-9].json")):   # <model_tag>/<perf_id>/runK.json
        rec = json.loads(path.read_text(encoding="utf-8"))
        parsed = rec.get("parsed") or {}
        model, run, p, flag = rec["model"], rec["run"], rec["perf_id"], rec.get("flag", "")
        for u in parsed.get("iu_judgments", []):
            judg.append([model, run, p, u.get("iu_id"), u.get("judgment"), u.get("evidence", ""), u.get("note", ""), flag])
        for s in parsed.get("segment_scores", []):
            scores.append([model, run, p, s.get("seg_id"), s.get("content"), s.get("expression"), flag])
        for e in parsed.get("expression_errors", []):
            errors.append([model, run, p, e.get("seg_id"), e.get("quote", ""), e.get("type"), e.get("severity"), e.get("correction", ""), flag])
        # 요약 (평가지 요약 시트와 같은 계산)
        c = Counter(u.get("judgment") for u in parsed.get("iu_judgments", []))
        n = sum(c.values())
        et = [e.get("type") or "" for e in parsed.get("expression_errors", [])]
        n_err = sum(1 for t in et if t.startswith(("문법-", "어휘-")))
        n_major = sum(1 for e in parsed.get("expression_errors", []) if (e.get("type") or "").startswith(("문법-", "어휘-")) and e.get("severity") == "중대")
        n_add = sum(1 for t in et if t.startswith("내용-"))
        cs = [s.get("content") for s in parsed.get("segment_scores", []) if isinstance(s.get("content"), int)]
        es = [s.get("expression") for s in parsed.get("segment_scores", []) if isinstance(s.get("expression"), int)]
        summary.append([model, run, p, n, c["정확"], c["부분 전달"], c["누락"], c["오역"], c["왜곡"],
                        round(c["정확"] / n, 4) if n else "", round((c["정확"] + 0.5 * c["부분 전달"]) / n, 4) if n else "",
                        n_err, n_major, n_add,
                        round(sum(cs) / len(cs), 3) if cs else "", round(sum(es) / len(es), 3) if es else "", flag])

    def dump(name, header, rows):
        with (out / name).open("w", encoding="utf-8-sig", newline="") as f:
            w = csv.writer(f); w.writerow(header); w.writerows(rows)
        print(f"{name}: {len(rows)}행")

    dump("ai_내용판정.csv", ["model", "run", "perf_id", "iu_id", "judgment", "evidence", "note", "flag"], judg)
    dump("ai_구간점수.csv", ["model", "run", "perf_id", "seg_id", "content", "expression", "flag"], scores)
    dump("ai_표현오류.csv", ["model", "run", "perf_id", "seg_id", "quote", "type", "severity", "correction", "flag"], errors)
    dump("ai_요약.csv", ["model", "run", "perf_id", "판정 수", "정확", "부분 전달", "누락", "오역", "왜곡",
                       "내용 정확률", "가중 전달률", "표현 오류 수", "중대 오류 수", "첨가 수",
                       "구간 내용 점수 평균", "구간 표현 점수 평균", "flag"], summary)


if __name__ == "__main__":
    main()
