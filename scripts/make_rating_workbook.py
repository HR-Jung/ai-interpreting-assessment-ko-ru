# -*- coding: utf-8 -*-
"""
make_rating_workbook.py
=======================
prepare_dataset.py 가 만든 CSV와 '정보단위' 목록으로 평가자용 엑셀 파일을 만듭니다.
평가자마다 한 부씩 만들고(예: R1, R2), 각자 독립적으로 채웁니다.

엑셀 안의 시트
--------------
  안내        : 무엇을 어디에 채우는지, 판정 기준과 오류 유형 정의
  원문정본    : 시험 원문을 구간(S01…)·문장(S01.1…) 단위로 정리한 것
  정보단위    : 내용 평가의 기준이 되는 원문 정보단위(U01…)
  통역        : 학생별·구간별 통역 전사 (원문과 나란히)
                [채움] 같은 행에 구간 점수(내용·표현 1~4점)와 표현 오류 칸(오류 1~6, 각 인용·유형·심각도)
                — 2026-10-23 결정: 따로 있던 '구간점수'·'표현오류' 시트를 이 시트의 오른쪽 열로 합쳤습니다.
  내용판정    : [채움] 정보단위마다 정확/부분 전달/누락/오역/왜곡 판정
  요약        : 위 시트를 자동 집계 (수식)

실행 방법 (예)
--------------
    python make_rating_workbook.py --clean 02_clean/T01 --task T01 \
        --rater R1 --out 03_rating/평가지_T01_R1.xlsx

필요한 패키지: openpyxl (엑셀 파일 쓰기)
"""

import argparse
import csv
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

# ---------------------------------------------------------------------------
# 1. 평가 범주
# ---------------------------------------------------------------------------
# 내용 판정: 정보단위마다 하나를 고릅니다.
#   - '부분 전달'은 2026-10-22 결정으로 추가했습니다.
#   - 경계: 부분 전달 = 일부가 '빠짐', 왜곡 = 대응은 되지만 의미가 '바뀜', 오역 = '틀림'.
CONTENT_LABELS = ["정확", "부분 전달", "누락", "오역", "왜곡"]
CONTENT_DEFS = [
    ("정확", "정보단위의 의미가 빠짐없이 전달됨. 바꿔 말하기·압축·대명사로 받기는 의미가 같으면 '정확'. "
             "러시아어 표현에 오류가 있어도 의미가 통하면 '정확'(표현 오류는 표현오류 시트에 따로 기록)."),
    ("부분 전달", "정보단위의 핵심 의미는 전달되었으나 일부 요소(수식어, 연도·회차·지명 같은 세부, 열거 항목 일부 등)가 빠짐. "
                  "전달된 부분은 원문과 어긋나지 않아야 함(어긋나면 오역 또는 왜곡)."),
    ("누락", "정보단위가 통역에 없거나, 핵심 의미가 전달되지 않음."),
    ("오역", "원문과 다른 의미로 전달됨. 수치·고유명사·주체·관계가 틀린 경우, 그리고 어휘를 잘못 골라 의미가 바뀐 경우를 포함."),
    ("왜곡", "정보는 대응되지만 의미가 변형됨: 정도의 약화·과장, 범위의 일반화·특수화, 논리 관계(원인·조건·대조 등)의 변경."),
]

# 정보단위 중요도 
IMPORTANCE_DEFS = [
    ("핵심", "문장의 주 명제. 빠지면 그 구간의 요지가 손상됨. 문장이 수치로만 이루어지면 그 수치도 핵심."),
    ("부차", "주 명제에 딸린 세부: 시간·장소·회차, 예시, 열거 항목, 보충 수치 등."),
    ("의례", "호칭·인사·감사처럼 정보 전달보다 의례 기능을 하는 단위."),
]

# 표현 오류 유형: '대분류-소분류' 형식의 한 목록으로 둡니다(드롭다운 1개로 고르기 쉽게).
#   - 2026-10-22 결정: 어휘를 잘못 골라 의미가 바뀐 경우는 '내용판정'에서 오역으로만 기록하고,
#     여기에는 의미가 유지된 어색한 어휘 사용(연어 등)만 기록합니다. 그래서 '어휘-어휘 선택'을 없앴습니다.
EXPRESSION_TYPES = [
    "문법-격 지배", "문법-일치(성·수·격)", "문법-동사(상·시제·태)", "문법-전치사",
    "문법-어순·문장 구조", "문법-기타(어형·수 등)",
    "어휘-연어", "어휘-부자연스러운 어휘(의미 유지)", "어휘-용어·고유명사(형태·표기)",
    "어휘-문체·격식", "어휘-기타",
    "내용-첨가",   # 시험 원고에 없는 내용을 덧붙임 (2026-10-23: 원 연설문 구분은 없앰 — 기준은 시험 원고 하나)
]
# 통역 시트에 둘 표현 오류 칸의 수 
N_ERROR_SLOTS = 6
EXPRESSION_DEFS = [
    # 문법 유형의 경계 규칙 (2026-10-22 결정)
    ("문법-전치사", "전치사를 잘못 골랐거나, 빠뜨렸거나, 불필요하게 넣음. 예: посещали во Владивосток (→ посещали Владивосток). "
                   "전치사와 뒤 명사의 격이 함께 틀리면(в территории ↔ на территории) 여기에 1건만 기록."),
    ("문법-격 지배", "전치사는 맞고 뒤 명사의 격이 틀림. 예: с тёплым прием (→ приёмом). "
                    "전치사 없는 동사 지배(посещать + 대격)와 수사 뒤 격도 여기에 기록."),
    ("문법-일치(성·수·격)", "형용사·대명사와 명사, 주어와 술어의 성·수·격이 어긋남."),
    ("문법-어순·문장 구조", "어순이 이해를 방해하거나 문장 구조가 성립하지 않음. 다시 시작했는데도 문장이 끝까지 성립하지 않는 경우 포함."),
    ("문법-기타(어형·수 등)", "명사의 수, 격은 맞게 골랐으나 어미 형태가 틀린 경우 등. 예: выражаю благодарности (→ благодарность)."),
    ("어휘-연어", "단어 자체의 의미는 맞지만 함께 쓰이는 말과 어울리지 않음. 예: принять роль (→ сыграть роль)."),
    ("어휘-부자연스러운 어휘(의미 유지)", "의미는 통하지만 러시아어 화자가 그 맥락에서 쓰지 않는 단어."),
    ("어휘-용어·고유명사(형태·표기)", "가리키는 대상은 맞지만 공식 명칭·표준 형태가 아님. 대상이 틀리면 내용 오역."),
    ("어휘-문체·격식", "공식 연설 맥락에 맞지 않는 구어·속어. 구어체 자체는 오류가 아님."),
    ("내용-첨가", "시험 원고에 없는 내용을 덧붙임. 표현 오류 수에는 넣지 않고 첨가 수로 따로 셉니다. 심각도는 비워도 됩니다. "
                "덧붙인 말 때문에 원고의 뜻이 바뀌었으면 첨가가 아니라 해당 정보단위의 오역·왜곡으로 '내용판정'에서 판정합니다."),
    ("공통 규칙", "어휘를 잘못 골라 의미가 바뀌면 오류 칸에 적지 않고 '내용판정'에서 오역(또는 왜곡)으로만 판정합니다."),
]
SEVERITY = ["경미", "중대"]
SEVERITY_DEFS = [
    ("경미", "청자가 문맥으로 쉽게 보완할 수 있어 이해에 지장이 없음."),
    ("중대", "의미를 이해하는 데 상당한 노력이 들거나, 청자가 잘못 이해할 수 있음."),
]
# 구간 점수: 내용과 표현을 따로 매깁니다(2026-10-22 결정: 필수).
#   - 2026-10-22 결정: 개수가 아니라 비율·인상으로 기술.
CONTENT_SCORE_DEFS = [
    (4, "핵심 정보와 부차 정보가 거의 모두 전달됨. 청자가 원문 내용을 그대로 얻음."),
    (3, "핵심 정보는 모두 전달되고, 부차 정보는 대부분 전달됨."),
    (2, "핵심 정보 일부가 빠지거나 틀려서 청자가 요지의 일부만 얻음."),
    (1, "핵심 정보 대부분이 빠지거나 틀려서 구간의 요지가 전달되지 않음. 통역이 없는 구간도 1점."),
]
EXPR_SCORE_DEFS = [
    (4, "자연스러운 러시아어. 어색한 곳이 거의 없음."),
    (3, "가끔 어색하거나 틀린 곳이 있지만 바로 이해됨."),
    (2, "틀린 곳이 잦거나 이해를 방해하는 오류가 있어 듣는 데 노력이 듦."),
    (1, "문장이 자주 무너져 이해가 어려움."),
]

# 판정 규칙 (2026-10-22 결정)
JUDGING_RULES = [
    "자기수정은 최종형으로 판정합니다. 같은 말 반복, 틀렸다가 맞게 고친 것은 오류가 아닙니다. 고쳤는데 최종형도 틀리면 최종형으로 1건만 기록합니다.",
    "말을 끊고 다시 시작한 경우 버린 조각은 평가하지 않고, 다시 시작한 문장으로 판정합니다. 다시 시작했는데도 문장이 성립하지 않으면 '문법-어순·문장 구조'로 기록합니다.",
    "전사의 ' / '(앞뒤에 공백이 있는 빗금)는 학생이 스스로 고친 지점입니다(예: учасние / участие). '2/3' 같은 분수와 구별하려고 앞뒤에 공백을 둡니다. 자기수정 횟수는 요약 시트에서 자동으로 세며 점수에는 넣지 않습니다.",
    "열거 정보단위(U18 아홉 분야, U49 세 항목): 모두 전달 = 정확, 일부 빠짐 = 부분 전달, 하나도 없음 = 누락, '여러 분야에서'처럼 뭉뚱그림 = 왜곡(일반화).",
    "수치 정보단위: '약'이 빠진 정도는 정확, 값이나 단위가 틀리면 오역, 연도·회차만 빠지면 부분 전달.",
    "평가 기준은 시험 원고('원문정본' 시트, 통역 시트의 원문 열) 하나입니다. 시험 원고에 없는 내용을 덧붙인 것은 오류 칸에 '내용-첨가'로 기록하고 구간 내용 점수에는 반영하지 않습니다.",
    "철자와 구두점은 전사자의 산물이므로 평가하지 않습니다.",
]

# 내용판정 시트 '근거 인용' 칸 작성법 (2026-10-26 결정). AI 프롬프트에도 같은 규칙(ai_prompt.py).
EVIDENCE_RULES = [
    "그대로 복사합니다. 바꿔 쓰거나 고쳐 적지 않습니다. 빗금(' / ')이 있는 부분이면 빗금까지 그대로 가져옵니다. 나중에 AI의 근거 인용과 자동으로 대조하려면 글자가 전사와 같아야 합니다.",
    "해당 단위에 대응하는 부분만 가져옵니다. 문장 전체가 아니라 그 정보단위를 담은 구절 정도면 됩니다. 길이는 몇 단어에서 한 절 정도입니다.",
    "'누락'이면 비워 둡니다. 통역에 해당 부분이 없으니 인용할 것이 없습니다. 메모에 '없음'이라고 적을 필요도 없습니다.",
    "다른 구간에서 찾았으면 구간 번호를 앞에 적습니다. 동시통역이라 통역이 늦게 나와 다음 구간 칸에 적혀 있을 수 있습니다. 예: [S03] Дальний Восток …",
    "'부분 전달'이면 전달된 부분을 인용합니다. 빠진 부분은 인용할 수 없으므로, 무엇이 빠졌는지는 메모 칸에 짧게 적으면 합의 단계에서 도움이 됩니다(예: '지명 빠짐').",
]

# ---------------------------------------------------------------------------
# 2. 서식 (색, 글꼴, 테두리)
# ---------------------------------------------------------------------------
FONT = "Arial"
HEAD_FILL = PatternFill("solid", fgColor="D9D9D9")   # 제목 행: 회색
INPUT_FILL = PatternFill("solid", fgColor="FFF2CC")  # 평가자가 채우는 칸: 연노랑
EXAMPLE_FONT = Font(name=FONT, italic=True, color="808080")
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
WRAP = Alignment(wrap_text=True, vertical="top")


def read_csv(path: Path) -> list[dict]:
    """CSV 파일을 [{열이름: 값}, …] 목록으로 읽습니다."""
    with path.open(encoding="utf-8-sig") as f:
        return list(csv.DictReader(f))


def write_table(ws, header: list[str], rows: list[list], widths: list[int],
                input_cols: tuple = ()) -> None:
    """
    시트에 표를 씁니다.
      header     : 첫 행 제목
      rows       : 데이터 행들
      widths     : 열 너비 (글자 수 단위)
      input_cols : 평가자가 채우는 열 번호(1부터). 연노랑으로 칠합니다.
    """
    ws.append(header)
    for cell in ws[1]:
        cell.font = Font(name=FONT, bold=True)
        cell.fill = HEAD_FILL
        cell.border = BORDER
        cell.alignment = WRAP
    for r in rows:
        ws.append(r)
    for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
        for cell in row:
            cell.font = Font(name=FONT)
            cell.alignment = WRAP
            cell.border = BORDER
            if cell.column in input_cols:
                cell.fill = INPUT_FILL
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"                       # 제목 행 고정
    ws.auto_filter.ref = ws.dimensions           # 열마다 필터 단추


def add_list_validation(ws, col_letter: str, first_row: int, last_row: int,
                        values: list[str], prompt: str) -> None:
    """지정한 열에 드롭다운(목록에서만 고르기)을 겁니다."""
    dv = DataValidation(type="list", formula1='"' + ",".join(values) + '"',
                        allow_blank=True, showErrorMessage=True)
    dv.error = "목록에 있는 값만 고를 수 있습니다."
    dv.prompt = prompt
    dv.showInputMessage = True
    ws.add_data_validation(dv)
    dv.add(f"{col_letter}{first_row}:{col_letter}{last_row}")


def main() -> None:
    parser = argparse.ArgumentParser(description="평가자용 엑셀 만들기")
    parser.add_argument("--clean", required=True, help="prepare_dataset.py 결과 폴더")
    parser.add_argument("--task", default="T01")
    parser.add_argument("--rater", required=True, help="평가자 코드, 예: R1")
    parser.add_argument("--ius", default=None, help="정보단위 CSV (기본: <task>_정보단위_확정.csv)")
    parser.add_argument("--out", required=True)
    args = parser.parse_args()

    clean = Path(args.clean)
    sentences = read_csv(clean / f"{args.task}_원문정본_문장.csv")
    aligned = read_csv(clean / f"{args.task}_구간정렬.csv")
    ius = read_csv(Path(args.ius) if args.ius else clean / f"{args.task}_정보단위_확정.csv")

    perf_ids = sorted({a["perf_id"] for a in aligned})
    seg_ids = sorted({s["seg_id"] for s in sentences})
    # 구간별 원문을 한 덩어리로 (통역 시트에서 나란히 보여 주기 위해)
    seg_text = {sg: " ".join(s["text"] for s in sentences if s["seg_id"] == sg) for sg in seg_ids}
    # (수행, 구간) → 통역문
    target = {(a["perf_id"], a["seg_id"]): a for a in aligned}

    wb = Workbook()

    # ---------------- 안내 ----------------
    ws = wb.active
    ws.title = "안내"
    lines = [
        (f"평가지 — 과제 {args.task} / 평가자 {args.rater}", True),
        ("이 파일은 평가자 한 사람용입니다. 다른 평가자의 파일이나 AI 결과는 평가를 마칠 때까지 보지 않습니다.", False),
        ("연노랑 칸만 채웁니다. 코드(P01, S01, U01 등)와 다른 칸은 고치지 않습니다.", False),
        ("", False),
        ("채우는 순서", True),
        ("1. '통역' 시트에서 한 학생(perf_id)의 통역을 구간마다 원문과 나란히 읽습니다. 원문·통역 열은 고정되어 있어 오른쪽으로 넘겨도 보입니다.", False),
        ("2. 같은 행의 '내용 점수'·'표현 점수' 칸에 그 구간의 점수를 따로 1~4점으로 매깁니다(필수). 정보단위 판정을 하기 전에, 그 구간을 청자로서 들었을 때의 전체 인상으로 매기고 나중에 고치지 않습니다.", False),
        (f"3. 같은 행의 오른쪽 '오류 1'~'오류 {N_ERROR_SLOTS}' 칸에 그 구간의 러시아어 문법·어휘 오류를 하나씩 적습니다(인용 → 유형 고르기 → 심각도 고르기). "
         f"오류가 {N_ERROR_SLOTS}개를 넘으면 나머지는 '메모' 칸에 적어 둡니다. 시험 원고에 없는 내용을 덧붙인 경우도 오류 칸에 '내용-첨가'로 적습니다.", False),
        ("4. '내용판정' 시트에서 그 학생의 정보단위(U01…)마다 판정을 고르고, 근거가 되는 통역 부분을 '근거 인용'에 붙여 넣습니다.", False),
        ("5. '요약' 시트는 자동으로 계산됩니다. 미판정·미입력 칸이 모두 0이 되면 끝입니다.", False),
        ("", False),
        ("판정 규칙", True),
        *[(f"· {r}", False) for r in JUDGING_RULES],
        ("", False),
        ("내용 판정 기준 (정보단위마다 하나)", True),
        *[(f"· {k}: {v}", False) for k, v in CONTENT_DEFS],
        ("· 판정 예: U23 '2019년 45만 명이 러시아 방문' → 통역에 'в 2019 году 450 тысяч'가 있으면 '정확', 수치가 다르면 '오역', 연도·수치가 모두 없으면 '누락'.", False),
        ("· 판정 예: U30 '2019년 카자흐스탄 누르술탄의 제12차 포럼' → 연도와 회차는 있는데 지명이 빠졌으면 '부분 전달', 회차가 틀렸으면 '오역'.", False),
        ("· 판정 예: '꾸준히 증가'를 '조금 늘었다'로 옮겼으면 정보는 대응되지만 정도가 바뀌었으므로 '왜곡'.", False),
        ("", False),
        ("근거 인용 칸 작성법 ('내용판정' 시트)", True),
        *[(f"· {r}", False) for r in EVIDENCE_RULES],
        ("", False),
        ("정보단위 중요도 ('정보단위'·'내용판정' 시트의 '중요도' 열, 평가자는 고치지 않음)", True),
        *[(f"· {k}: {v}", False) for k, v in IMPORTANCE_DEFS],
        ("", False),
        ("표현 오류 유형 (통역 시트의 '오류 n 유형' 칸)", True),
        *[(f"· {t}", False) for t in EXPRESSION_TYPES],
        *[(f"· {k}: {v}", False) for k, v in EXPRESSION_DEFS],
        ("· 기록 예: 오류 1 인용 'Начиная с предки' / 유형 '문법-격 지배' / 심각도 '경미'. 수정안(→ с предков)은 인용 뒤에 괄호로 적어도 됩니다.", False),
        ("", False),
        ("심각도", True),
        *[(f"· {k}: {v}", False) for k, v in SEVERITY_DEFS],
        ("", False),
        ("구간 점수 — 내용 (필수, 1~4점)", True),
        *[(f"· {k}점 — {v}", False) for k, v in CONTENT_SCORE_DEFS],
        ("구간 점수 — 표현 (필수, 1~4점)", True),
        *[(f"· {k}점 — {v}", False) for k, v in EXPR_SCORE_DEFS],
        ("· 통역이 전혀 없는 구간은 내용 1점으로 하고 표현 점수는 비운 채 메모에 '통역 없음'이라고 적습니다.", False),
        ("", False),
        ("주의", True),
        ("· 평가 기준은 시험에서 실제로 읽은 원고('원문정본' 시트, 통역 시트의 원문 열) 하나입니다.", False),
        ("· 예: 원고에는 '주요 교역국 가운데 하나'인데 통역이 '5대 교역국'이면, U59의 의미('주요 교역국')는 전달되었으므로 '정확'으로 판정하고, 덧붙은 '5대'는 오류 칸에 '내용-첨가'로 따로 남깁니다.", False),
        ("· 동시통역은 원문보다 늦게 나오므로, 학생이 통역을 앞뒤 칸에 적었을 수 있습니다. 정보단위를 판정할 때 해당 구간뿐 아니라 바로 앞뒤 구간의 통역도 확인하고, 다른 구간에서 찾았으면 '근거 인용' 앞에 그 구간 번호를 적습니다(예: [S03] Дальний Восток …).", False),
        ("· 정보단위 목록과 중요도는 2026년 10월 26일에 확정한 것입니다(59개: 핵심 29, 부차 20, 의례 10). 평가 중에 바꾸지 않습니다.", False),
        ("· 시험 원고의 마지막 문장(고려인 동포·우즈베키스탄 국민 체류 문장)은 시험 당일 읽지 않았으므로 원고와 정보단위에서 뺐습니다(구간 S01~S11).", False),
    ]
    for text, bold in lines:
        ws.append([text])
        ws.cell(row=ws.max_row, column=1).font = Font(name=FONT, bold=bold, size=12 if bold else 11)
    ws.column_dimensions["A"].width = 120
    for row in ws.iter_rows():
        row[0].alignment = Alignment(wrap_text=True, vertical="top")

    # ---------------- 원문정본 ----------------
    ws = wb.create_sheet("원문정본")
    write_table(ws, ["seg_id", "sent_id", "원문(시험 원고)", "비고"],
                [[s["seg_id"], s["sent_id"], s["text"], s.get("note", "")] for s in sentences],
                [8, 9, 90, 34])

    # ---------------- 정보단위 ----------------
    ws = wb.create_sheet("정보단위")
    write_table(ws, ["iu_id", "seg_id", "sent_id", "정보단위", "유형", "중요도", "비고"],
                [[u["iu_id"], u["seg_id"], u["sent_id"], u["iu_text"], u["iu_type"],
                  u.get("importance", ""), u["note"]] for u in ius],
                [8, 8, 9, 60, 10, 8, 50])

    # ---------------- 통역 (+ 구간 점수 + 표현 오류 칸) ----------------
    # 열 배치 (2026-10-23 결정: 점수와 오류를 원문·통역 바로 옆에 둡니다)
    #   A perf_id | B seg_id | C 원문 | D 학생 통역 | E 내용 점수 | F 표현 점수
    #   G~        오류 1 인용 | 오류 1 유형 | 오류 1 심각도 | 오류 2 인용 | … (N_ERROR_SLOTS벌, 3열씩)
    #   그 뒤     메모 | 단어 수 | 행 상태
    ws = wb.create_sheet("통역")
    ERR_FIRST_COL = 7                                   # G = 오류 1 인용
    n_err_cols = 3 * N_ERROR_SLOTS
    MEMO_COL = ERR_FIRST_COL + n_err_cols               # 메모
    WORDS_COL = MEMO_COL + 1                            # 단어 수
    STATE_COL = MEMO_COL + 2                            # 행 상태
    rows = []
    for p in perf_ids:
        for sg in seg_ids:
            a = target[(p, sg)]
            rows.append([p, sg, seg_text[sg], a["target_text"], "", ""]
                        + [""] * n_err_cols
                        + ["", int(a["n_words"]), a["row_state"]])
    header = ["perf_id", "seg_id", "원문 구간(시험 원고)", "학생 통역", "내용 점수(1~4)", "표현 점수(1~4)"]
    widths = [10, 8, 48, 52, 9, 9]
    for k in range(1, N_ERROR_SLOTS + 1):
        header += [f"오류 {k} 인용", f"오류 {k} 유형", f"오류 {k} 심각도"]
        widths += [30, 22, 8]
    header += ["메모", "단어 수", "행 상태"]
    widths += [30, 8, 14]
    # 평가자가 채우는 칸: 점수 2열 + 오류 칸 전부 + 메모
    input_cols = tuple(range(5, MEMO_COL + 1))
    write_table(ws, header, rows, widths, input_cols=input_cols)
    ws.freeze_panes = "E2"                              # 제목 행과 A~D(코드·원문·통역)를 고정
    last_t = ws.max_row
    # 구간 점수: 1~4 정수만
    dv = DataValidation(type="whole", operator="between", formula1="1", formula2="4",
                        allow_blank=True, showErrorMessage=True)
    dv.error = "1~4 사이의 정수만 입력합니다."
    ws.add_data_validation(dv)
    dv.add(f"E2:F{last_t}")
    # 오류 칸: 유형·심각도 드롭다운
    type_cols, sev_cols = [], []
    for k in range(N_ERROR_SLOTS):
        t_col = get_column_letter(ERR_FIRST_COL + 3 * k + 1)
        s_col = get_column_letter(ERR_FIRST_COL + 3 * k + 2)
        type_cols.append(t_col)
        sev_cols.append(s_col)
        add_list_validation(ws, t_col, 2, last_t, EXPRESSION_TYPES, "오류 유형")
        add_list_validation(ws, s_col, 2, last_t, SEVERITY, "경미/중대")
    # 오류 칸의 데이터 행 높이를 조금 키워 인용이 보이게 합니다.
    for r in range(2, last_t + 1):
        ws.row_dimensions[r].height = 90

    # ---------------- 내용판정 ----------------
    ws = wb.create_sheet("내용판정")
    rows = []
    for p in perf_ids:
        for sg in seg_ids:
            first = True
            for u in [u for u in ius if u["seg_id"] == sg]:
                # 학생 통역은 그 구간의 첫 정보단위 행에만 보여 줍니다(화면이 너무 길어지지 않게).
                a = target[(p, sg)]
                if not first:
                    shown = ""
                elif a["target_text"]:
                    shown = a["target_text"]
                elif a["row_state"] == "원고 전용 구간":
                    shown = "(학생 표에 이 구간의 행이 없음 — 앞 구간 칸 끝을 확인)"
                else:
                    shown = f"({a['row_state']} — 앞뒤 구간 칸을 확인)"
                rows.append([p, sg, u["iu_id"], u.get("importance", ""), u["iu_text"], shown, "", "", ""])
                first = False
    # 열: A perf_id / B seg_id / C iu_id / D 중요도 / E 정보단위 / F 학생 통역 / G 판정 / H 근거 인용 / I 메모
    write_table(ws, ["perf_id", "seg_id", "iu_id", "중요도", "정보단위", "학생 통역(구간)", "판정", "근거 인용", "메모"],
                rows, [10, 8, 7, 7, 42, 60, 10, 40, 25], input_cols=(7, 8, 9))
    last = ws.max_row
    add_list_validation(ws, "G", 2, last, CONTENT_LABELS, "/".join(CONTENT_LABELS) + " 중 하나")
    # '근거 인용' 제목 칸에 작성법을 메모(마우스를 올리면 보이는 설명)로 붙입니다.
    from openpyxl.comments import Comment
    tip = Comment("근거 인용 작성법\n" + "\n".join(f"· {r}" for r in EVIDENCE_RULES), "연구팀")
    tip.width, tip.height = 420, 330                     # 메모 상자 크기(픽셀)
    ws["H1"].comment = tip

    # ---------------- 요약 (수식) ----------------
    # 수식은 엑셀이 열 때마다 다시 계산하므로, 평가가 진행되는 대로 숫자가 바뀝니다.
    ws = wb.create_sheet("요약")
    # 열 배치
    #  A perf_id | B 정보단위 수 | C 정확 | D 부분 전달 | E 누락 | F 오역 | G 왜곡 | H 미판정
    #  I 내용 정확률 | J 가중 전달률 | K 핵심 단위 정확률
    #  L 단어 수 | M 표현 오류 수 | N 중대 표현 오류 | O 100단어당 표현 오류 | P 첨가 수
    #  Q 구간 내용 점수 평균 | R 구간 표현 점수 평균 | S 내용 점수 미입력 | T 표현 점수 미입력
    header = ["perf_id", "정보단위 수", "정확", "부분 전달", "누락", "오역", "왜곡", "미판정",
              "내용 정확률", "가중 전달률", "핵심 단위 정확률",
              "단어 수", "표현 오류 수", "중대 표현 오류", "100단어당 표현 오류", "첨가 수",
              "구간 내용 점수 평균", "구간 표현 점수 평균", "내용 점수 미입력", "표현 점수 미입력",
              "내용 정확률(의례 제외)", "가중 전달률(의례 제외)", "자기수정 수"]
    write_table(ws, header, [], [10, 10, 7, 9, 7, 7, 7, 8, 10, 10, 11, 8, 10, 10, 12, 8, 12, 12, 10, 10,
                                 12, 12, 10])
    J = "내용판정!$G:$G"      # 판정 열
    # 통역 시트의 열 이름(수식에서 쓰기 위해 글자로 바꿉니다)
    T_ID = "통역!$A:$A"
    T_CS, T_ES = "통역!$E:$E", "통역!$F:$F"                       # 내용 점수, 표현 점수
    T_WORDS = f"통역!${get_column_letter(WORDS_COL)}:${get_column_letter(WORDS_COL)}"
    # 통역 시트의 데이터 범위(제목 행 다음부터 마지막 행까지). SUMPRODUCT는 열 전체보다 범위를 정해 주는 편이 빠릅니다.
    t_ids, t_txt = f"통역!$A$2:$A${last_t}", f"통역!$D$2:$D${last_t}"

    def count_errors(a: str, pattern: str, severity: str | None = None) -> str:
        """
        학생 a의 오류 칸(오류 1~N의 '유형' 열) 가운데 pattern('문법-*' 등)에 맞는 칸 수를 세는 수식 조각.
        오류 칸이 여러 벌이므로 유형 열마다 COUNTIFS를 하나씩 만들어 더합니다. (* 는 '아무 글자나')
        severity를 주면 같은 벌의 '심각도' 열이 그 값인 것만 셉니다.
        """
        parts = []
        for t_col, s_col in zip(type_cols, sev_cols):
            cond = f'{T_ID},{a},통역!${t_col}:${t_col},"{pattern}"'
            if severity:
                cond += f',통역!${s_col}:${s_col},"{severity}"'
            parts.append(f"COUNTIFS({cond})")
        return "+".join(parts)

    for i, p in enumerate(perf_ids, start=2):
        a = f"$A{i}"
        who = f"내용판정!$A:$A,{a}"
        nr = f'{who},내용판정!$D:$D,"<>의례"'          # 의례가 아닌 단위만
        judged_nr = f'COUNTIFS({nr},{J},"<>")'          # 그중 판정을 마친 단위 수
        # 표현 오류는 '문법-…'과 '어휘-…' 유형만 셉니다. 첨가는 따로 셉니다.
        expr = count_errors(a, "문법-*") + "+" + count_errors(a, "어휘-*")
        expr_major = count_errors(a, "문법-*", "중대") + "+" + count_errors(a, "어휘-*", "중대")
        ws.append([
            p,
            f"=COUNTIFS({who})",
            *[f'=COUNTIFS({who},{J},"{lab}")' for lab in CONTENT_LABELS],   # C~G
            f"=B{i}-SUM(C{i}:G{i})",
            # 판정을 끝낸 단위가 하나도 없으면 빈칸
            f'=IF(SUM(C{i}:G{i})=0,"",C{i}/SUM(C{i}:G{i}))',
            # 가중 전달률: 정확 1점, 부분 전달 0.5점(잠정), 나머지 0점
            f'=IF(SUM(C{i}:G{i})=0,"",(C{i}+0.5*D{i})/SUM(C{i}:G{i}))',
            # 핵심 단위만 보고 계산한 정확률
            f'=IFERROR(COUNTIFS({who},내용판정!$D:$D,"핵심",{J},"정확")'
            f'/(COUNTIFS({who},내용판정!$D:$D,"핵심")-COUNTIFS({who},내용판정!$D:$D,"핵심",{J},"")),"")',
            f"=SUMIFS({T_WORDS},{T_ID},{a})",
            f"={expr}",
            f"={expr_major}",
            f'=IF(L{i}=0,"",M{i}/L{i}*100)',
            "=" + count_errors(a, "내용-첨가*"),
            f'=IFERROR(AVERAGEIFS({T_CS},{T_ID},{a}),"")',
            f'=IFERROR(AVERAGEIFS({T_ES},{T_ID},{a}),"")',
            f'=COUNTIFS({T_ID},{a},{T_CS},"")',
            f'=COUNTIFS({T_ID},{a},{T_ES},"")',
            # U, V: 의례 단위를 뺀 값 (2026-10-22 결정: 넣은 값과 뺀 값을 모두 보고)
            f'=IFERROR(COUNTIFS({nr},{J},"정확")/{judged_nr},"")',
            f'=IFERROR((COUNTIFS({nr},{J},"정확")+0.5*COUNTIFS({nr},{J},"부분 전달"))/{judged_nr},"")',
            # W: 자기수정 수 = 전사에 들어 있는 " / " 표시의 개수.
            #    LEN(글) - LEN(" / "를 지운 글) 은 지워진 글자 수이므로 3(공백·빗금·공백)으로 나눕니다.
            #    "2/3" 같은 분수와 섞이지 않도록 앞뒤에 공백이 있는 빗금만 셉니다.
            f'=SUMPRODUCT(({t_ids}={a})*(LEN({t_txt})-LEN(SUBSTITUTE({t_txt}," / ",""))))/3',
        ])
        for cell in ws[i]:
            cell.font = Font(name=FONT)
            cell.border = BORDER
        for col in (9, 10, 11, 21, 22):
            ws.cell(row=i, column=col).number_format = "0.0%"
        ws.cell(row=i, column=15).number_format = "0.0"
        ws.cell(row=i, column=17).number_format = "0.00"
        ws.cell(row=i, column=18).number_format = "0.00"
    note_row = len(perf_ids) + 3
    notes = [
        "내용 정확률 = 정확 / 판정한 정보단위 수.",
        "가중 전달률 = (정확 + 0.5 × 부분 전달) / 판정한 정보단위 수. 0.5는 잠정값이며 연구팀이 정하면 수식을 바꿉니다.",
        "핵심 단위 정확률 = 중요도 '핵심' 단위 가운데 정확의 비율.",
        f"표현 오류 수는 통역 시트의 오류 1~{N_ERROR_SLOTS} 유형 칸을 센 것이며 '내용-첨가'는 넣지 않고 '첨가 수'로 따로 셉니다. 단어 수는 통역 시트의 자동 집계값입니다.",
        "표현 점수 미입력에는 '통역 없음'으로 비워 둔 구간도 포함됩니다.",
        "의례 제외 값은 중요도 '의례' 단위를 빼고 다시 계산한 것입니다(논문에는 두 값을 모두 보고).",
        "자기수정 수는 전사의 ' / ' 표시(앞뒤 공백 포함) 개수이며 점수에는 넣지 않습니다(기술통계용).",
    ]
    for k, text in enumerate(notes):
        ws.cell(row=note_row + k, column=1, value=text).font = Font(name=FONT, italic=True, color="595959")

    out = Path(args.out)
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out)
    print(f"저장: {out}  (수행 {len(perf_ids)}개, 내용판정 {len(ius) * len(perf_ids)}행)")


if __name__ == "__main__":
    main()
