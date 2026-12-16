# -*- coding: utf-8 -*-
"""
run_ai_eval.py
==============
두 LLM(OpenAI, Gemini)에 학생 8명의 통역을 각각 3회씩 평가하게 하고(총 48회), 결과를 저장·점검합니다.

설계 (연구 방법 3.4절)
----------------------
- 대화창이 아니라 API로 호출합니다. 호출마다 새 대화이므로 앞선 평가가 뒤에 영향을 주지 않습니다.
- 한 호출 = 학생 한 명. 프롬프트는 ai_prompt.py 가 만들며, 인간 평가자 지침과 같습니다.
- 생성 설정(온도 등)은 모델 기본값을 그대로 쓰고, 어떤 모델·버전을 언제 썼는지 기록합니다.
- 출력은 자동 점검을 거칩니다. 점검에 걸리면 같은 조건으로 다시 호출하고(최대 --max-retries 회),
  실패한 시도도 모두 보관하여 '무효 횟수'를 논문에 보고할 수 있게 합니다.

자동 점검 항목
--------------
  1. JSON으로 읽히는가
  2. segment_scores: 구간 id가 정확히 한 번씩, 점수는 1~4 정수(표현 점수는 통역 없는 구간만 null 허용)
  3. iu_judgments: 정보단위 id가 정확히 한 번씩, 판정 값이 목록 안에 있는가,
     누락이 아닌 판정의 evidence가 비어 있지 않고 실제 전사에 있는가
  4. expression_errors: type이 목록 안에 있는가, severity가 목록 안(내용-첨가는 null 허용)에 있는가,
     quote가 실제 전사에 있는가
  "전사에 있는가"는 공백·대소문자·' / ' 표시를 무시하고 글자가 이어서 나오는지로 봅니다.

저장 구조
---------
  <out>/<model_tag>/<perf_id>/run<k>_try<n>.json   : 호출 하나의 전체 기록(프롬프트 해시, 응답 원문, 점검 결과, 토큰 수, 시각)
  <out>/<model_tag>/<perf_id>/run<k>.json           : 그 회차의 최종 채택본(점검 통과본, 또는 재시도 뒤에도 실패하면 마지막 시도 + flag)
  <out>/log.csv                                     : 호출마다 한 줄(모델, 학생, 회차, 시도, 통과 여부, 실패 사유)

실행 방법 (예)
--------------
    export OPENAI_API_KEY=...   GEMINI_API_KEY=...
    python run_ai_eval.py --clean out3/02_clean/T01 --task T01 --out out3/04_ai \
        --openai-model <모델명> --gemini-model <모델명> --runs 3
  확인용:
    python run_ai_eval.py ... --dry-run         # 프롬프트만 파일로 저장하고 호출하지 않음
    python run_ai_eval.py ... --mock            # API 대신 가짜 응답으로 점검·저장 흐름만 시험

필요한 패키지: openai, google-genai  (pip install openai google-genai)
"""

import argparse
import csv
import hashlib
import json
import os
import random
import re
import time
from datetime import datetime, timezone
from pathlib import Path

from ai_prompt import build_prompt, load_task, seg_ids_of, transcript_rows
from make_rating_workbook import CONTENT_LABELS, EXPRESSION_TYPES, SEVERITY


# ---------------------------------------------------------------------------
# 1. 전사 안에서 인용문을 찾기 위한 정규화
# ---------------------------------------------------------------------------
def norm(text: str) -> str:
    """공백·' / '·대소문자·구두점 차이를 지워, '글자가 이어서 나오는가'만 비교할 수 있게 합니다."""
    text = text.replace(" / ", " ")
    text = re.sub(r"[^\w]+", "", text, flags=re.UNICODE)   # 글자·숫자만 남김
    return text.casefold()


def strip_seg_prefix(quote: str) -> str:
    """
    근거 인용 앞의 구간 표시 '[S03] '를 떼어 냅니다(2026-10-26 규칙: 다른 구간에서 찾으면 앞에 구간 번호를 적음).
    떼지 않으면 'S03'이라는 글자까지 전사에서 찾게 되어, 맞는 인용도 '전사에 없음'으로 걸립니다.
    """
    return re.sub(r"^\s*\[\s*S\d+\s*\]\s*", "", quote)


def found_in(quote: str, haystack_norm: str) -> bool:
    """
    인용이 전사에 있는지 봅니다.
    - 앞의 [S03] 표시는 떼고 봅니다.
    - '…'나 '...'로 중간을 줄였으면, 줄임표로 나뉜 조각이 각각 전사에 있으면 통과로 봅니다.
    """
    quote = strip_seg_prefix(quote)
    pieces = [norm(x) for x in re.split(r"…|\.\.\.", quote)]
    pieces = [x for x in pieces if x]
    return bool(pieces) and all(x in haystack_norm for x in pieces)


# ---------------------------------------------------------------------------
# 2. 응답 점검
# ---------------------------------------------------------------------------
def extract_json(text: str) -> dict:
    """응답에서 JSON을 꺼냅니다. 코드 펜스(```json … ```)가 붙어 와도 처리합니다."""
    text = text.strip()
    m = re.search(r"```(?:json)?\s*(\{.*\})\s*```", text, flags=re.S)
    if m:
        text = m.group(1)
    return json.loads(text)


def validate(resp: dict, data: dict, perf_id: str) -> list[str]:
    """점검에 걸린 항목을 문장 목록으로 돌려줍니다. 비어 있으면 통과."""
    problems = []
    seg_ids = seg_ids_of(data)
    rows = transcript_rows(data, perf_id)
    full = norm(" ".join(a["target_text"] for a in rows))
    empty_segs = {a["seg_id"] for a in rows if not a["target_text"]}

    # 2-1. 구간 점수
    ss = resp.get("segment_scores")
    if not isinstance(ss, list):
        problems.append("segment_scores 없음")
    else:
        ids = [s.get("seg_id") for s in ss]
        if sorted(ids) != seg_ids:
            problems.append(f"segment_scores 구간 id 불일치: {ids}")
        for s in ss:
            c, e = s.get("content"), s.get("expression")
            if not (isinstance(c, int) and 1 <= c <= 4):
                problems.append(f"{s.get('seg_id')} content 값 오류: {c}")
            if e is None:
                if s.get("seg_id") not in empty_segs:
                    problems.append(f"{s.get('seg_id')} expression null인데 통역이 있음")
            elif not (isinstance(e, int) and 1 <= e <= 4):
                problems.append(f"{s.get('seg_id')} expression 값 오류: {e}")

    # 2-2. 정보단위 판정
    ij = resp.get("iu_judgments")
    if not isinstance(ij, list):
        problems.append("iu_judgments 없음")
    else:
        ids = [u.get("iu_id") for u in ij]
        want = [u["iu_id"] for u in data["ius"]]
        if sorted(ids) != sorted(want):
            missing = sorted(set(want) - set(ids)); extra = sorted(set(ids) - set(want))
            dup = sorted({x for x in ids if ids.count(x) > 1})
            problems.append(f"iu_judgments id 불일치: 빠짐={missing} 추가={extra} 중복={dup}")
        for u in ij:
            j = u.get("judgment")
            if j not in CONTENT_LABELS:
                problems.append(f"{u.get('iu_id')} 판정 값 오류: {j}")
                continue
            ev = (u.get("evidence") or "").strip()
            if j != "누락":
                if not ev:
                    problems.append(f"{u.get('iu_id')} evidence 비어 있음({j})")
                elif not found_in(ev, full):
                    problems.append(f"{u.get('iu_id')} evidence가 전사에 없음: {ev[:40]}")

    # 2-3. 표현 오류
    ee = resp.get("expression_errors")
    if not isinstance(ee, list):
        problems.append("expression_errors 없음(빈 배열이라도 필요)")
    else:
        for k, e in enumerate(ee):
            t, sv, q = e.get("type"), e.get("severity"), (e.get("quote") or "").strip()
            if t not in EXPRESSION_TYPES:
                problems.append(f"오류#{k} type 값 오류: {t}")
            if sv is None:
                if t and not str(t).startswith("내용-"):
                    problems.append(f"오류#{k} severity 없음({t})")
            elif sv not in SEVERITY:
                problems.append(f"오류#{k} severity 값 오류: {sv}")
            if t and str(t).startswith("내용-") and not q:
                pass                      # 첨가는 인용이 없을 수도 있음(덧붙인 말이 길 때) — 허용
            elif not found_in(q, full):
                problems.append(f"오류#{k} quote가 전사에 없음: {q[:40]}")
            if e.get("seg_id") not in seg_ids:
                problems.append(f"오류#{k} seg_id 오류: {e.get('seg_id')}")
    return problems


# ---------------------------------------------------------------------------
# 3. 모델 호출 (각 제공사의 SDK)
# ---------------------------------------------------------------------------
def call_openai(model: str, prompt: str) -> tuple[str, dict]:
    """OpenAI 호출. JSON 모드를 켜서 JSON만 돌려받습니다. (응답 본문, 사용량·메타) 반환."""
    from openai import OpenAI
    client = OpenAI()                                        # OPENAI_API_KEY 환경변수 사용
    r = client.chat.completions.create(
        model=model,
        messages=[{"role": "user", "content": prompt}],
        response_format={"type": "json_object"},
        # 온도 등 생성 설정은 기본값 그대로 (설계 3.4절)
    )
    meta = {"model_reported": r.model, "usage": r.usage.model_dump() if r.usage else None, "id": r.id}
    return r.choices[0].message.content, meta


def call_gemini(model: str, prompt: str) -> tuple[str, dict]:
    """Gemini 호출. response_mime_type을 JSON으로 지정합니다."""
    from google import genai
    client = genai.Client(api_key=os.environ["GEMINI_API_KEY"])
    r = client.models.generate_content(
        model=model, contents=prompt,
        config={"response_mime_type": "application/json"},
    )
    um = getattr(r, "usage_metadata", None)
    meta = {"model_reported": getattr(r, "model_version", model),
            "usage": {k: getattr(um, k, None) for k in ("prompt_token_count", "candidates_token_count", "total_token_count")} if um else None}
    return r.text, meta


def call_mock(model: str, prompt: str, data: dict, perf_id: str, rng: random.Random) -> tuple[str, dict]:
    """API 없이 점검·저장 흐름을 시험하기 위한 가짜 응답. 가끔 일부러 틀린 답을 섞습니다."""
    rows = transcript_rows(data, perf_id)
    ss = [{"seg_id": a["seg_id"], "content": rng.randint(1, 4),
           "expression": None if not a["target_text"] else rng.randint(1, 4)} for a in rows]
    texts = [a["target_text"] for a in rows if a["target_text"]]
    ij = []
    for u in data["ius"]:
        j = rng.choice(CONTENT_LABELS)
        ev = "" if j == "누락" else " ".join(rng.choice(texts).split()[:4])
        if rng.random() < 0.02:
            ev = "이 문장은 전사에 없음"            # 일부러 틀린 근거
        ij.append({"iu_id": u["iu_id"], "judgment": j, "evidence": ev, "note": ""})
    ee = [{"seg_id": rows[0]["seg_id"], "quote": " ".join(texts[0].split()[:2]),
           "type": "문법-격 지배", "severity": "경미", "correction": ""}]
    return json.dumps({"segment_scores": ss, "iu_judgments": ij, "expression_errors": ee}, ensure_ascii=False), {"mock": True}


# ---------------------------------------------------------------------------
# 4. 본 흐름
# ---------------------------------------------------------------------------
def main() -> None:
    ap = argparse.ArgumentParser()
    ap.add_argument("--clean", required=True)
    ap.add_argument("--task", default="T01")
    ap.add_argument("--out", required=True)
    ap.add_argument("--openai-model", default=None, help="예: gpt-… (쓰지 않으면 건너뜀)")
    ap.add_argument("--gemini-model", default=None, help="예: gemini-… (쓰지 않으면 건너뜀)")
    ap.add_argument("--runs", type=int, default=3)
    ap.add_argument("--max-retries", type=int, default=2, help="점검 실패 시 재호출 횟수")
    ap.add_argument("--perf", default=None, help="특정 학생만 (예: T01-P01)")
    ap.add_argument("--sleep", type=float, default=2.0, help="호출 사이 대기(초)")
    ap.add_argument("--dry-run", action="store_true", help="프롬프트만 저장")
    ap.add_argument("--mock", action="store_true", help="가짜 응답으로 흐름 시험")
    args = ap.parse_args()

    data = load_task(Path(args.clean), args.task)
    perf_ids = sorted({a["perf_id"] for a in data["aligned"]})
    if args.perf:
        perf_ids = [p for p in perf_ids if p == args.perf]
    out = Path(args.out)
    out.mkdir(parents=True, exist_ok=True)

    # 프롬프트를 먼저 모두 만들어 저장합니다(논문 부록·재현용). 같은 학생이면 모델·회차에 관계없이 같은 프롬프트입니다.
    prompts = {}
    (out / "prompts").mkdir(exist_ok=True)
    for p in perf_ids:
        txt = build_prompt(data, p)
        prompts[p] = txt
        (out / "prompts" / f"{p}.txt").write_text(txt, encoding="utf-8")
    print(f"프롬프트 {len(prompts)}개 저장: {out/'prompts'}")
    if args.dry_run:
        return

    models = []
    if args.mock:
        models = [("mock-A", "mock"), ("mock-B", "mock")]
    else:
        if args.openai_model:
            models.append((args.openai_model, "openai"))
        if args.gemini_model:
            models.append((args.gemini_model, "gemini"))
    if not models:
        raise SystemExit("--openai-model 또는 --gemini-model 을 지정하세요 (또는 --mock)")

    log_path = out / "log.csv"
    new_log = not log_path.exists()
    log = open(log_path, "a", encoding="utf-8-sig", newline="")
    logw = csv.writer(log)
    if new_log:
        logw.writerow(["time_utc", "model", "perf_id", "run", "try", "passed", "n_problems", "problems"])

    rng = random.Random(0)
    for model, provider in models:
        tag = re.sub(r"[^\w.-]+", "_", model)
        for p in perf_ids:
            pdir = out / tag / p
            pdir.mkdir(parents=True, exist_ok=True)
            for k in range(1, args.runs + 1):
                final_path = pdir / f"run{k}.json"
                if final_path.exists():              # 이미 끝난 회차는 건너뜀(중단 후 재개 가능)
                    print(f"건너뜀(이미 있음): {tag} {p} run{k}")
                    continue
                record = None
                for t in range(1, args.max_retries + 2):
                    started = datetime.now(timezone.utc).isoformat(timespec="seconds")
                    try:
                        if provider == "openai":
                            text, meta = call_openai(model, prompts[p])
                        elif provider == "gemini":
                            text, meta = call_gemini(model, prompts[p])
                        else:
                            text, meta = call_mock(model, prompts[p], data, p, rng)
                        parsed, problems = None, []
                        try:
                            parsed = extract_json(text)
                        except Exception as e:                 # noqa: BLE001
                            problems = [f"JSON 해석 실패: {e}"]
                        if parsed is not None:
                            problems = validate(parsed, data, p)
                    except Exception as e:                     # noqa: BLE001  (네트워크·API 오류)
                        text, meta, parsed, problems = "", {"error": repr(e)}, None, [f"호출 실패: {e!r}"]
                    passed = not problems
                    record = {
                        "model": model, "provider": provider, "perf_id": p, "run": k, "try": t,
                        "time_utc": started, "prompt_sha256": hashlib.sha256(prompts[p].encode()).hexdigest(),
                        "meta": meta, "raw_text": text, "parsed": parsed, "problems": problems, "passed": passed,
                    }
                    (pdir / f"run{k}_try{t}.json").write_text(json.dumps(record, ensure_ascii=False, indent=1), encoding="utf-8")
                    logw.writerow([started, model, p, k, t, passed, len(problems), " | ".join(problems)[:500]])
                    log.flush()
                    print(f"{tag} {p} run{k} try{t}: {'통과' if passed else '실패 ' + str(len(problems)) + '건'}")
                    if passed:
                        break
                    time.sleep(args.sleep)
                # 채택본: 통과본이면 그대로, 끝내 실패면 마지막 시도를 flag와 함께 저장
                record["flag"] = "" if record["passed"] else "점검 실패(재시도 소진)"
                final_path.write_text(json.dumps(record, ensure_ascii=False, indent=1), encoding="utf-8")
                time.sleep(args.sleep)
    log.close()
    print("완료. 기록:", log_path)


if __name__ == "__main__":
    main()
