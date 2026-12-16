# AI 통역 평가와 인간 평가의 비교: 분석 코드와 프롬프트

한국어→러시아어 동시통역 학습자 전사본을 인간 평가자 2명과 대형 언어 모델(LLM) 2종이 같은 지침으로 평가하고, 그 결과를 비교한 연구의 분석 코드와 AI 평가 프롬프트입니다.

> 논문 서지 사항은 게재가 확정된 뒤에 적습니다.

## 들어 있는 것

| 경로 | 내용 |
|---|---|
| `prompt/evaluation_prompt_ko.txt` | AI에 입력한 프롬프트(평가 지침과 출력 형식). 시험 원고, 정보단위 목록, 학생 전사본이 들어가는 자리는 생략 표시 |
| `scripts/make_rating_workbook.py` | 평가자용 평가지(xlsx) 작성. 판정 값, 오류 유형, 점수 기준, 판정 규칙의 정의가 이 파일에 있음 |
| `scripts/ai_prompt.py` | AI 평가 프롬프트 작성. 정의는 `make_rating_workbook.py`에서 불러오므로 평가지와 프롬프트의 지침이 같음 |
| `scripts/run_ai_eval.py` | 두 모델의 API 호출, 출력 형식 점검, 재시도, 저장 |
| `scripts/export_ai_results.py` | AI 출력(JSON)을 평가지와 같은 모양의 CSV로 정리 |
| `scripts/load_ratings.py` | 평가자가 채운 평가지(xlsx)를 읽고 빠진 곳과 형식 오류를 점검 |
| `scripts/agreement.py` | 일치도 지표 계산: Cohen's κ, 이차가중 κ(QWK), ICC(2,1), Fleiss' κ, 표현 오류 대응과 F1 |
| `scripts/make_consensus_sheet.py` | 두 평가자의 결과를 대조하여 합의 작업지 작성 |
| `scripts/build_consensus.py` | 채운 합의 작업지로 합의본 작성 |
| `scripts/ai_data.py` | AI 출력(JSON)을 인간 평가 자료와 같은 모양으로 변환, 3회 실행의 다수결 취합 |
| `scripts/analyze.py` | 연구문제 1~3의 분석표를 엑셀 파일 하나로 출력 |
| `scripts/supplementary_analysis.py` | 보충 분석: 오역·왜곡 통합 시 일치도, 평가자 간 불일치의 내용, 청취 평가 상관의 민감도 점검 |

## 들어 있지 않은 것

연구 참여자 보호를 위해 다음 자료는 공개하지 않습니다. 학생 제출 파일을 정리하는 전처리 스크립트도 원자료를 다루므로 넣지 않았습니다.

- 학생 통역 전사본과 녹음
- 평가자가 채운 평가지, 합의본, AI 출력 원자료(전사본 인용이 들어 있음)
- 학생 코드와 실명의 대응표, 청취 평가 녹음 코드 대응표

자료의 파일 이름과 형식은 `data/README.md`에 적어 두었습니다.

## 실행 환경

- Python 3.13
- openpyxl 3.1.5, SciPy 1.18.1 (`pip install -r requirements.txt`)
- AI 평가를 실행할 때만: `openai`, `google-genai` 패키지와 두 회사의 API 키

일치도 지표(κ, QWK, ICC, Fleiss' κ, F1)는 각 지표의 정의에 따라 표준 라이브러리로 직접 계산하며, Spearman 순위상관만 `scipy.stats.spearmanr`를 사용합니다.

## 실행 순서

### 평가지 작성과 AI 평가

API 키는 코드에 적지 않고 환경 변수로 넣습니다.

```bash
cd scripts
export OPENAI_API_KEY=...      # 본인의 키
export GEMINI_API_KEY=...

# 평가자용 평가지 만들기(평가자마다 한 부)
python make_rating_workbook.py --clean ../data/clean --task T01 --rater R1 --out ../data/평가지_T01_R1.xlsx

# 프롬프트만 만들어 확인(API를 호출하지 않음)
python run_ai_eval.py --clean ../data/clean --task T01 --out ../data/out --dry-run

# 본 실행: 학생 8명 × 3회 × 2모델 = 48회. 중단되면 같은 명령을 다시 실행(끝난 회차는 건너뜀)
python run_ai_eval.py --clean ../data/clean --task T01 --out ../data/out --openai-model gpt-6-astra --gemini-model gemini-4-argon --runs 3

# AI 출력을 표로 정리
python export_ai_results.py --ai ../data/out --out ../data/tables
```

`run_ai_eval.py`는 출력마다 형식을 점검하고, 걸리면 같은 조건으로 다시 호출합니다(회차당 최대 3회 시도). 모든 시도는 `run<회차>_try<시도>.json`과 `log.csv`에 남습니다.

### 채택본 재선정

`run_ai_eval.py`의 인용 점검은 실행 당시의 규칙입니다. 이 규칙은 근거 인용 중간에 들어간 구간 표시(`…, [S02] …`)를 처리하지 못해, 한 모델의 한 학생 출력이 모두 '인용이 전사에 없음'으로 걸렸습니다. 분석에서는 구간 표시를 인용을 나누는 표시로 보도록 규칙을 보완하고(`load_ratings.py`의 `found_in`), 회차마다 보완한 규칙을 처음 통과한 시도를 채택본으로 다시 골랐습니다. 같은 규칙이 `supplementary_analysis.py`의 `read_ai_majority`에 구현되어 있습니다.

### 합의본 작성과 분석

```bash
cd scripts

# 1) 두 평가자의 평가지를 대조하여 합의 작업지 만들기
python make_consensus_sheet.py --r1 ../data/평가지_T01_R1.xlsx --r2 ../data/평가지_T01_R2.xlsx --out ../data/합의작업지_T01.xlsx

# 2) (평가자가 합의 작업지를 채운 뒤) 합의본 만들기
python build_consensus.py --r1 ../data/평가지_T01_R1.xlsx --r2 ../data/평가지_T01_R2.xlsx --sheet ../data/합의작업지_T01.xlsx --out ../data/합의본_T01.xlsx

# 3) 본 분석
python analyze.py --r1 ../data/평가지_T01_R1.xlsx --r2 ../data/평가지_T01_R2.xlsx --sheet ../data/합의작업지_T01.xlsx --ai ../data/out --clean ../data/clean --out ../data/분석결과_T01.xlsx

# 4) 보충 분석
python supplementary_analysis.py --r1 ../data/평가지_T01_R1.xlsx --r2 ../data/평가지_T01_R2.xlsx --cons ../data/합의본_T01.xlsx --ai ../data/out --l1 ../data/청취평가_L1.xlsx --l2 ../data/청취평가_L2.xlsx --map ../data/청취평가_대응표_연구자용.csv
```

## AI 평가 조건

- 모델: `gpt-6-astra`(OpenAI), `gemini-4-argon`(Google). API 호출, 설정은 기본값
- 실행일: 2026년 11월 8일
- 프롬프트: 한국어, 사용자 메시지 하나(시스템 메시지 없음), 입출력 시범 예시 없음(zero-shot)
- 학생 8명 × 3회 × 2모델 = 48회. 출력 형식 점검을 통과하지 못한 실행은 다시 실행

## 이용

코드는 자유롭게 살펴보고 고쳐 쓸 수 있습니다. 이용할 때는 논문을 인용해 주십시오.
