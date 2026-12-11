# /// script
# requires-python = ">=3.10"
# dependencies = ["openpyxl>=3.1"]
# ///
"""hr-risk: 인사 데이터 엑셀 → 퇴직위험_결과_YYYYMM.xlsx (+ 가명표_YYYYMM.xlsx)

PLAN.md의 규칙을 코드로 옮긴 것이다. 규칙을 바꿀 때는 PLAN.md를 먼저 고치고 여기를 맞춘다.

실행:  uv run hr_risk.py --input <인사데이터.xlsx> [--out <폴더>]
종료 코드: 0 결과를 냄 / 1 검수 실패라 결과를 안 냄 / 2 입력 문제로 멈춤
마지막 줄에 실행 요약 JSON 한 줄을 출력한다.
"""
from __future__ import annotations

import argparse
import hashlib
import json
import math
import os
import re
import sys
import tempfile
import unicodedata
from collections import defaultdict
from datetime import date, datetime, timedelta

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font

# ── PLAN.md에서 사람이 정한 값 ──────────────────────────────────────────
FIXED_FIRST_LINE = "점수는 HR이 먼저 볼 순서이며 퇴사 확률이 아니다."
TOP_RATIO, TOP_MID_RATIO = 0.10, 0.30          # 상 10%, 상+중 30% (결정 8)
W_POSITION, W_COUNT = 0.7, 0.3                  # 위치 70% + 가산 30% (결정 4)
MIN_SIGNALS = 6                                 # 판정한 신호가 이보다 적으면 미분류
FORBIDDEN_WORDS = ["확률", "위험합니다", "곧 그만", "때문", "면담하세요"]   # 표시만 (완료 조건 9)
# 점수 입력에 넣지 않는 열 (핸드북 3-2 + 같은 이유로 더한 것)
EXCLUDED_COLUMNS = {"name", "sex", "birth_date", "age", "nationality", "marital_status",
                    "residence_district", "education", "sick_days"}
GRADE_POINTS = {"S": 5, "A": 4, "B": 3, "C": 2, "D": 1}

# key, 이름, 무게(묶음), 나쁜 쪽, 단위, 점수 입력으로 쓰는 (시트, 열)
SIGNALS = [
    ("rating", "평가 등급", 1.5, "low", "점", [("hr_performance_reviews", "final_rating")]),
    ("raise_pct", "연봉 인상률", 1.5, "low", "%", [("hr_compensation_history", "change_pct")]),
    ("months_since_raise", "마지막 인상 후 기간", 1.5, "high", "개월", [("hr_compensation_history", "effective_from")]),
    ("promo_hold", "승진 심사 보류", 1.5, "high", "", [("hr_promotion_reviews", "result")]),
    ("months_since_promo", "승진 후 기간", 1.5, "high", "개월", [("hr_personnel_actions", "effective_date")]),
    ("contract_days", "계약 종료까지 남은 기간", 1.5, "low", "일", [("v_employees_current", "contract_end_date")]),
    ("overtime", "야근", 1.3, "high", "시간", [("v_attendance_monthly", "overtime_hours")]),
    ("late_absent", "지각·결근", 1.3, "high", "회", [("v_attendance_monthly", "late_count"), ("v_attendance_monthly", "absent_days")]),
    ("survey", "설문 점수", 1.3, "low", "점", [("hr_survey_answers", "value")]),
    ("oncall", "당직", 1.3, "high", "회", [("hr_oncall_shifts", "week_start")]),
    ("leave", "연차 사용", 1.3, "high", "일", [("hr_leave_requests", "requested_days")]),
    ("training", "교육 수료", 1.1, "low", "건", [("hr_training_enrollments", "completed_at")]),
]
SIG = {s[0]: s for s in SIGNALS}
# 결과 「신호」 시트에 적는 나쁜 쪽 · 재는 법 (PLAN.md 3번 표)
SIGNAL_DOC = {
    "rating": ("낮을수록", "기준일 전에 확정된 마지막 평가 (S 5 · A 4 · B 3 · C 2 · D 1)"),
    "raise_pct": ("낮을수록", "마지막 정기 인상의 인상률"),
    "months_since_raise": ("길수록", "마지막 인상(없으면 입사)부터 개월 수"),
    "promo_hold": ("보류되면", "승진 심사에서 보류된 적이 있으면 해당"),
    "months_since_promo": ("길수록", "마지막 승진 발령(없으면 입사)부터 개월 수"),
    "contract_days": ("가까울수록", "계약직만. 계약 종료까지 남은 일수"),
    "overtime": ("많을수록", "최근 3개월 월평균 연장근로"),
    "late_absent": ("많을수록", "최근 3개월 지각 + 결근 (병가 제외)"),
    "survey": ("낮을수록", "마지막 설문의 5점 문항 평균. 미응답은 판정 안 함"),
    "oncall": ("많을수록", "최근 3개월 당직 횟수"),
    "leave": ("많을수록", "최근 3개월 승인된 연차 일수"),
    "training": ("적을수록", "최근 12개월 수료 건수"),
}
GROUP = {1.5: "1군", 1.3: "2군", 1.1: "3군"}
# 신호 표의 시트 말고도 설문 신호가 같이 읽는 시트
EXTRA_SHEETS = {"survey": ["hr_surveys", "hr_survey_questions", "hr_survey_responses"]}

# 기준일 뒤 기록을 지울 때 보는 날짜 열
DATE_COLUMNS = {
    "hr_compensation_history": "effective_from",
    "hr_promotion_reviews": "decided_at",
    "hr_personnel_actions": "effective_date",
    "hr_performance_reviews": "finalized_at",
    "hr_leave_requests": "start_date",
    "hr_training_enrollments": "completed_at",
    "hr_oncall_shifts": "week_start",
    "hr_surveys": "closed_at",
}


class Stop(Exception):
    """입력 문제로 멈춤 (종료 코드 2)."""


# ── 값 변환 ─────────────────────────────────────────────────────────────
EXCEL_EPOCH = date(1899, 12, 30)


def to_date(v):
    if v is None or v == "":
        return None
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    if isinstance(v, (int, float)):
        return EXCEL_EPOCH + timedelta(days=int(v))
    s = str(v).strip()
    if re.fullmatch(r"\d+(\.\d+)?", s):
        return EXCEL_EPOCH + timedelta(days=int(float(s)))
    m = re.match(r"(\d{4})-(\d{2})-(\d{2})", s)
    if m:
        return date(int(m[1]), int(m[2]), int(m[3]))
    return None


def to_float(v):
    if v is None or v == "":
        return None
    try:
        return float(v)
    except (TypeError, ValueError):
        return None


def month_key(d: date) -> str:
    return f"{d.year:04d}-{d.month:02d}"


def months_back(d: date, n: int) -> date:
    """d가 속한 달부터 n-1달 전 달의 1일 (n=3 → 최근 3개월의 시작일)."""
    y, m = d.year, d.month - (n - 1)
    while m <= 0:
        m += 12
        y -= 1
    return date(y, m, 1)


def months_between(a: date, b: date) -> float:
    return round((b - a).days / 30.4375, 1)


def fmt(v, unit=""):
    if v is None:
        return "-"
    if isinstance(v, float) and not v.is_integer():
        return f"{v:.1f}{unit}"
    return f"{int(v)}{unit}"


# ── 읽기 ────────────────────────────────────────────────────────────────
def read_sheets(path):
    wb = load_workbook(path, read_only=True, data_only=True)
    sheets = {}
    for ws in wb.worksheets:
        rows = ws.iter_rows(values_only=True)
        try:
            header = [str(h).strip() if h is not None else "" for h in next(rows)]
        except StopIteration:
            sheets[ws.title] = []
            continue
        sheets[ws.title] = [dict(zip(header, r)) for r in rows if any(c is not None for c in r)]
    wb.close()
    return sheets


def base_date_of(sheets):
    if "개요" not in sheets:
        raise Stop("「개요」 시트가 없어 기준일을 알 수 없습니다. 기준일이 적힌 시트가 있는 파일인지 확인해 주세요.")
    found = None
    for r in sheets["개요"]:
        vals = list(r.values())
        if vals and str(vals[0]).strip() == "기준일":
            found = to_date(vals[1])
    # 머리글 줄이 「항목 | 내용」이 아닐 때를 대비해 머리글 쪽도 본다
    if found is None:
        raise Stop("「개요」 시트에 기준일이 없습니다. 실행한 날짜로 대신하지 않고 멈춥니다.")
    if "v_employees_current" not in sheets:
        raise Stop("직원 시트(v_employees_current)가 없습니다.")
    as_of = {to_date(e.get("as_of")) for e in sheets["v_employees_current"]}
    if as_of != {found}:
        raise Stop(f"「개요」의 기준일({found})과 직원 시트의 as_of({sorted(str(x) for x in as_of)})가 다릅니다. 어느 쪽이 맞는지 확인이 필요합니다.")
    return found


def missing_sheets(sheets):
    """신호용 시트 중 파일에 없는 것 → {시트: [그 시트를 쓰는 신호]}. 지어내지 않고 알린다."""
    need = defaultdict(list)
    for key, name, _, _, _, cols in SIGNALS:
        for sh in [s for s, _ in cols] + EXTRA_SHEETS.get(key, []):
            if name not in need[sh]:
                need[sh].append(name)
    return {sh: names for sh, names in need.items() if sh not in sheets}


def drop_after_base(sheets, AS):
    """기준일 뒤 기록을 지우고 시트별로 지운 건수를 센다."""
    removed = {}
    for name, col in DATE_COLUMNS.items():
        if name not in sheets:
            continue
        keep = [r for r in sheets[name] if (to_date(r.get(col)) or date.min) <= AS]
        removed[name] = len(sheets[name]) - len(keep)
        sheets[name] = keep
    if "v_attendance_monthly" in sheets:
        mk = month_key(AS)
        keep = [r for r in sheets["v_attendance_monthly"] if str(r.get("pay_month", ""))[:7] <= mk]
        removed["v_attendance_monthly"] = len(sheets["v_attendance_monthly"]) - len(keep)
        sheets["v_attendance_monthly"] = keep
    # 설문 응답·답변은 기준일 전에 마감된 설문 것만 남긴다
    ok_surveys = {r["survey_id"] for r in sheets.get("hr_surveys", [])}
    for name in ("hr_survey_responses",):
        if name in sheets:
            keep = [r for r in sheets[name] if r.get("survey_id") in ok_surveys]
            removed[name] = len(sheets[name]) - len(keep)
            sheets[name] = keep
    ok_resp = {r["response_id"] for r in sheets.get("hr_survey_responses", [])}
    if "hr_survey_answers" in sheets:
        keep = [r for r in sheets["hr_survey_answers"] if r.get("response_id") in ok_resp]
        removed["hr_survey_answers"] = len(sheets["hr_survey_answers"]) - len(keep)
        sheets["hr_survey_answers"] = keep
    return removed


# ── 신호 재기 (PLAN.md 3번 표) ───────────────────────────────────────────
def measure(sheets, emps, AS):
    """직원별 신호 값. 값이 없으면 None(판정 안 함). used_dates는 검사 6번용."""
    ids = set(emps)
    val = {e: {} for e in ids}
    used_dates = []
    w3 = months_back(AS, 3)            # 최근 3개월 시작일
    w12 = months_back(AS, 12)          # 최근 12개월 시작일
    m3 = {month_key(months_back(AS, k)) for k in (1, 2, 3)}

    def by_emp(name):
        g = defaultdict(list)
        for r in sheets.get(name, []):
            eid = str(r.get("employee_id"))
            if eid in ids:
                g[eid].append(r)
        return g

    hire = {e: to_date(emps[e].get("hire_date")) for e in ids}

    # 1 평가 등급: 기준일 전에 확정된 마지막 평가
    for eid, rows in by_emp("hr_performance_reviews").items():
        rows = [r for r in rows if str(r.get("status")) == "확정" and r.get("final_rating") in GRADE_POINTS]
        if rows:
            last = max(rows, key=lambda r: to_date(r["finalized_at"]))
            used_dates.append(to_date(last["finalized_at"]))
            val[eid]["rating"] = float(GRADE_POINTS[last["final_rating"]])

    # 2·3 연봉 인상률, 마지막 인상 후 기간
    comp = by_emp("hr_compensation_history")
    for eid in ids:
        raises = [r for r in comp.get(eid, []) if str(r.get("change_reason")) == "정기인상"]
        if raises:
            last = max(raises, key=lambda r: to_date(r["effective_from"]))
            d = to_date(last["effective_from"])
            used_dates.append(d)
            pct = to_float(last.get("change_pct"))
            if pct is not None:
                val[eid]["raise_pct"] = pct
            val[eid]["months_since_raise"] = months_between(d, AS)
        elif hire[eid]:
            val[eid]["months_since_raise"] = months_between(hire[eid], AS)

    # 4 승진 심사 보류: 보류된 적 있으면 1, 없으면 0
    held = {eid for eid, rows in by_emp("hr_promotion_reviews").items()
            if any(str(r.get("result")) == "보류" for r in rows)}
    if "hr_promotion_reviews" in sheets:
        for eid in ids:
            val[eid]["promo_hold"] = 1.0 if eid in held else 0.0

    # 5 승진 후 기간: 마지막 승진 발령(없으면 입사)부터
    acts = by_emp("hr_personnel_actions")
    for eid in ids:
        promos = [to_date(r["effective_date"]) for r in acts.get(eid, []) if str(r.get("action_type")) == "승진"]
        start = max(promos) if promos else hire[eid]
        if start:
            used_dates.append(start)
            val[eid]["months_since_promo"] = months_between(start, AS)

    # 6 계약 종료까지 남은 일수 (계약직만)
    for eid in ids:
        end = to_date(emps[eid].get("contract_end_date"))
        if end:
            val[eid]["contract_days"] = float((end - AS).days)

    # 7·8 야근, 지각·결근: 최근 3개월 (병가 sick_days는 읽지 않는다)
    att = by_emp("v_attendance_monthly")
    for eid in ids:
        rows = [r for r in att.get(eid, []) if str(r.get("pay_month", ""))[:7] in m3]
        if rows:
            ot = [to_float(r.get("overtime_hours")) or 0.0 for r in rows]
            val[eid]["overtime"] = round(sum(ot) / len(ot), 2)
            val[eid]["late_absent"] = float(sum((to_float(r.get("late_count")) or 0) + (to_float(r.get("absent_days")) or 0) for r in rows))

    # 9 설문 점수: 기준일 전 마지막 설문의 5점 문항 평균. 미응답이면 판정 안 함
    surveys = sorted(sheets.get("hr_surveys", []), key=lambda r: to_date(r["closed_at"]))
    if surveys:
        last_sv = surveys[-1]["survey_id"]
        used_dates.append(to_date(surveys[-1]["closed_at"]))
        likert = {r["question_id"] for r in sheets.get("hr_survey_questions", [])
                  if r.get("survey_id") == last_sv and str(r.get("scale")) == "likert5"}
        answered = {r["response_id"] for r in sheets.get("hr_survey_responses", [])
                    if r.get("survey_id") == last_sv and str(r.get("status")) == "응답"}
        per = defaultdict(list)
        for a in sheets.get("hr_survey_answers", []):
            if a.get("response_id") in answered and a.get("question_id") in likert:
                v = to_float(a.get("value"))
                if v is not None:
                    per[str(a.get("employee_id"))].append(v)
        for eid, vs in per.items():
            if eid in ids and vs:
                val[eid]["survey"] = round(sum(vs) / len(vs), 2)

    # 10 당직: 최근 3개월 횟수
    if "hr_oncall_shifts" in sheets:
        oc = by_emp("hr_oncall_shifts")
        for eid in ids:
            ds = [to_date(r["week_start"]) for r in oc.get(eid, [])]
            ds = [d for d in ds if d and w3 <= d <= AS]
            used_dates.extend(ds)
            val[eid]["oncall"] = float(len(ds))

    # 11 연차: 최근 3개월 승인된 연차 일수
    if "hr_leave_requests" in sheets:
        lv = by_emp("hr_leave_requests")
        for eid in ids:
            rows = [r for r in lv.get(eid, []) if str(r.get("leave_type")) == "연차" and str(r.get("status")) == "승인"]
            rows = [r for r in rows if w3 <= (to_date(r["start_date"]) or date.min) <= AS]
            used_dates.extend(to_date(r["start_date"]) for r in rows)
            val[eid]["leave"] = float(sum(to_float(r.get("requested_days")) or 0 for r in rows))

    # 12 교육: 최근 12개월 수료 건수
    if "hr_training_enrollments" in sheets:
        tr = by_emp("hr_training_enrollments")
        for eid in ids:
            ds = [to_date(r["completed_at"]) for r in tr.get(eid, []) if str(r.get("status")) == "수료"]
            ds = [d for d in ds if d and w12 <= d <= AS]
            used_dates.extend(ds)
            val[eid]["training"] = float(len(ds))

    after = sum(1 for d in used_dates if d and d > AS)
    return val, after


# ── 점수 (PLAN.md 점수 계산) ─────────────────────────────────────────────
def positions(values: dict, bad: str) -> dict:
    """「나쁜 쪽」 기준 위치 0~1. 같은 값은 같은 위치(평균 순위)."""
    items = sorted(((e, v if bad == "high" else -v) for e, v in values.items()), key=lambda t: t[1])
    n = len(items)
    if n == 0:
        return {}
    if n == 1:
        return {items[0][0]: 0.5}
    pos, i = {}, 0
    while i < n:
        j = i
        while j + 1 < n and items[j + 1][1] == items[i][1]:
            j += 1
        for k in range(i, j + 1):
            pos[items[k][0]] = ((i + j) / 2) / (n - 1)
        i = j + 1
    return pos


def score_all(val, cands, weights):
    pos_by_sig, mean_by_sig, cross = {}, {}, defaultdict(dict)
    for key, _, _, bad, _, _ in SIGNALS:
        vals = {e: val[e][key] for e in cands if key in val[e]}
        if not vals:
            continue
        pos_by_sig[key] = positions(vals, bad)
        m = sum(vals.values()) / len(vals)
        mean_by_sig[key] = m
        for e, v in vals.items():
            cross[e][key] = (v > m) if bad == "high" else (v < m)
    result = {}
    for e in cands:
        keys = [k for k in pos_by_sig if e in pos_by_sig[k]]
        if len(keys) < MIN_SIGNALS:
            result[e] = None
            continue
        wsum = sum(weights[k] for k in keys)
        position = sum(weights[k] * pos_by_sig[k][e] for k in keys) / wsum
        crossed = [k for k in keys if cross[e].get(k)]
        result[e] = {
            "score": W_POSITION * position + W_COUNT * len(crossed) / len(keys),
            "position": position,
            "crossed": crossed,
            "judged": keys,
        }
    return result, pos_by_sig, mean_by_sig


def assign_grades(scores: dict):
    """상 10% · 중 20% · 하 70%. 경계 동점은 위 등급으로."""
    ranked = sorted(scores, key=lambda e: -scores[e])
    n = len(ranked)
    k1, k2 = math.floor(n * TOP_RATIO), math.floor(n * TOP_MID_RATIO)
    r = lambda x: round(x, 9)
    cut1 = r(scores[ranked[k1 - 1]]) if k1 > 0 else math.inf
    cut2 = r(scores[ranked[k2 - 1]]) if k2 > 0 else math.inf
    grade = {}
    for e in ranked:
        s = r(scores[e])
        grade[e] = "상" if s >= cut1 else ("중" if s >= cut2 else "하")
    rank = {e: 1 + sum(1 for o in ranked if r(scores[o]) > r(scores[e])) for e in ranked}
    return grade, rank, k1, k2


def two_numbers(v, m, unit):
    """본인 값과 평균. 소수 첫째 자리로 쓰되, 둘이 같게 보이면 자리를 늘린다
    (본인 3.38 · 평균 3.42가 둘 다 「3.4」로 보여 「낮습니다」와 어긋나지 않게)."""
    count = unit in ("회", "일", "건")
    for d in (1, 2, 3):
        mean = f"{m:.{d}f}"
        mine = fmt(v) if count and float(v).is_integer() else f"{v:.{d}f}"
        if float(mine) != float(mean):
            break
    return f"{mine}{unit}", f"{mean}{unit}"


def sentence(key, v, m):
    """근거 문장: 사실만 쓴다 (결정 12)."""
    name, unit = SIG[key][1], SIG[key][4]
    mine, mean = two_numbers(v, m, unit)
    if key == "promo_hold":
        return "승진 심사에서 보류된 기록이 있습니다"
    if key == "rating":
        letter = {p: g for g, p in GRADE_POINTS.items()}.get(int(v), "?")
        return f"최근 평가가 회사 평균보다 낮습니다 (본인 {letter} · 평균 {m:.1f}점, S=5·D=1)"
    if key == "contract_days":
        return f"계약 종료까지 남은 기간이 계약직 평균보다 짧습니다 (본인 {fmt(v, unit)} · 평균 {fmt(round(m), unit)})"
    word = {"high": {"개월": "깁니다", "시간": "많습니다", "회": "많습니다", "일": "많습니다"},
            "low": {"%": "낮습니다", "점": "낮습니다", "건": "적습니다"}}[SIG[key][3]].get(unit, "다릅니다")
    prefix = {"overtime": "최근 3개월 월평균 야근이", "late_absent": "최근 3개월 지각·결근이",
              "oncall": "최근 3개월 당직이", "leave": "최근 3개월 연차 사용이",
              "training": "최근 12개월 교육 수료가", "survey": "최근 설문 점수가",
              "raise_pct": "마지막 연봉 인상률이", "months_since_raise": "마지막 인상 후 기간이",
              "months_since_promo": "마지막 승진(없으면 입사) 후 기간이"}[key]
    return f"{prefix} 회사 평균보다 {word} (본인 {mine} · 평균 {mean})"


# ── 가명 번호 (달이 바뀌어도 같은 사람은 같은 번호: 결정 20) ─────────────────
def find_prev_alias(out_dir, ym):
    """저장 폴더에서 이번 달까지의 가장 최근 가명표 경로. 없으면 None."""
    best = None
    if os.path.isdir(out_dir):
        for f in os.listdir(out_dir):
            m = re.fullmatch(r"가명표_(\d{6})\.xlsx", unicodedata.normalize("NFC", f))
            if m and m[1] <= ym and (best is None or m[1] > best[0]):
                best = (m[1], os.path.join(out_dir, f))
    return best[1] if best else None


def load_alias(path):
    """가명표 → ({사번: 가명 번호}, 가명 시작 연월). 시작 연월이 없는 옛 표는 파일 이름의 연월."""
    wb = load_workbook(path, read_only=True, data_only=True)
    mapping = {str(r[1]): str(r[0]) for r in list(wb["가명표"].iter_rows(values_only=True))[1:]
               if r and r[0] and r[1] is not None}
    start = None
    if "정보" in wb.sheetnames:
        start = next((str(r[1]) for r in wb["정보"].iter_rows(values_only=True) if r and r[0] == "가명 시작"), None)
    wb.close()
    if start is None:
        m = re.search(r"(\d{6})", unicodedata.normalize("NFC", os.path.basename(path)))
        start = m[1] if m else None
    return mapping, start


def assign_alias(emps, AS, ym, prev_path):
    """지난 가명표가 있으면 번호를 이어 쓰고, 새로 온 사람만 다음 번호를 준다.
    처음이면 사번 순서가 드러나지 않게 해시 순서로 매긴다. 나간 사람 번호는 다시 쓰지 않는다."""
    mapping, start = (load_alias(prev_path) if prev_path else ({}, None))
    start = start or ym
    new = sorted((e for e in emps if e not in mapping), key=lambda e: hashlib.sha256(f"{e}|{AS}".encode()).hexdigest())
    top = max((int(a[2:]) for a in mapping.values() if re.fullmatch(r"P-\d+", a)), default=0)
    for i, e in enumerate(new):
        mapping[e] = f"P-{top + i + 1:03d}"
    return mapping, start, len(new)


# ── 메인 ────────────────────────────────────────────────────────────────
def run(input_path, out_dir, prev_alias=None):
    sheets = read_sheets(input_path)
    AS = base_date_of(sheets)
    missing = missing_sheets(sheets)
    removed = drop_after_base(sheets, AS)
    label_rows = sheets.pop("퇴사라벨", None)      # 정답표: 점수 계산이 끝날 때까지 쓰지 않는다

    emps = {str(e["employee_id"]): e for e in sheets["v_employees_current"]}
    on_leave = {e for e, r in emps.items() if str(r.get("employment_status")) == "휴직"}
    cands = [e for e, r in emps.items() if str(r.get("employment_status")) == "재직"]
    other = set(emps) - on_leave - set(cands)

    val, used_after = measure(sheets, emps, AS)
    weights = {k: SIG[k][2] for k in SIG}
    res, pos_by_sig, mean_by_sig = score_all(val, cands, weights)
    unclassified = {e: "휴직" for e in on_leave}
    unclassified.update({e: f"재직 상태가 아님({emps[e].get('employment_status')})" for e in other})
    unclassified.update({e: f"판정한 신호가 {MIN_SIGNALS}개 미만" for e, r in res.items() if r is None})
    scored = {e: r for e, r in res.items() if r is not None}
    grade, rank, k1, k2 = assign_grades({e: r["score"] for e, r in scored.items()})
    N, total = len(scored), len(emps)

    # 가명 번호: 지난 가명표를 이어 쓴다 (--alias로 주거나, 저장 폴더에서 찾는다)
    ym = f"{AS.year:04d}{AS.month:02d}"
    prev_alias = prev_alias or find_prev_alias(out_dir, ym)
    alias_all, alias_start, alias_new = assign_alias(emps, AS, ym, prev_alias)
    alias = {e: alias_all[e] for e in emps}
    alias_note = (f"{alias_start[:4]}-{alias_start[4:]}부터 같은 사람은 같은 번호. "
                  + (f"{os.path.basename(prev_alias)}를 이어 씀 · 새 번호 {alias_new}명" if prev_alias
                     else "지난 가명표가 없어 이번에 새로 매김"))

    # 직원별
    emp_rows = []
    for e in sorted(emps, key=lambda x: (rank.get(x, 10**6), alias[x])):
        r, info = emps[e], scored.get(e)
        crossed = sorted(info["crossed"], key=lambda k: -pos_by_sig[k][e]) if info else []
        reasons = [sentence(k, val[e][k], mean_by_sig[k]) for k in crossed[:3]]
        cend = to_date(r.get("contract_end_date"))
        emp_rows.append([
            alias[e], r.get("division_name"), r.get("org_unit_name"), r.get("employment_type"),
            round(info["score"] * 100, 1) if info else None,
            rank.get(e), f"상위 {rank[e] / N * 100:.1f}%" if e in rank else None,
            grade.get(e, ""), unclassified.get(e, ""),
            len(crossed) if info else None, len(info["judged"]) if info else None,
            *(reasons + [""] * (3 - len(reasons))),
            f"D-{(cend - AS).days}" if cend else "",
        ])

    # 조직별
    teams = defaultdict(list)
    for e, r in emps.items():
        teams[(r.get("division_name"), r.get("org_unit_name"))].append(e)
    org_rows = []
    for (div, team), members in sorted(teams.items(), key=lambda t: (str(t[0][0]), str(t[0][1]))):
        c = {g: sum(1 for m in members if grade.get(m) == g) for g in ("상", "중", "하")}
        unc = sum(1 for m in members if m in unclassified)
        leaders = [m for m in members if str(emps[m].get("role_title")) == "팀장"]
        lead = "팀장 없음" if not leaders else ("있음" if any(grade.get(m) == "상" for m in leaders) else "없음")
        org_rows.append([div, team, len(members), c["상"], c["중"], c["하"], unc,
                         round(c["상"] / len(members) * 100, 1), lead])

    # 요약 3줄
    top_teams = sorted((r for r in org_rows if r[3] > 0), key=lambda r: (-r[3], -r[7]))[:3]
    line1 = "상 등급이 많은 팀: " + (", ".join(f"{r[1]} {r[3]}명({r[7]}%)" for r in top_teams) if top_teams else "없음")
    top_set = [e for e in scored if grade[e] == "상"]
    sig_cnt = defaultdict(int)
    for e in top_set:
        for k in scored[e]["crossed"]:
            sig_cnt[k] += 1
    common = sorted(sig_cnt.items(), key=lambda t: -t[1])[:3]
    line2 = f"상 등급 {len(top_set)}명에게 가장 많이 걸린 신호: " + ", ".join(f"{SIG[k][1]} {c}명" for k, c in common)

    # 채점 (점수 계산이 끝난 뒤에만 정답표를 읽는다)
    grading_rows, grading = [], None
    if label_rows:
        left = {str(r.get("employee_id")): str(r.get("left")).strip() in ("1", "1.0", "True") for r in label_rows}
        pop = [e for e in scored if e in left]
        base = sum(left[e] for e in pop) / len(pop) if pop else 0.0
        by_grade = {}
        for g in ("상", "중", "하"):
            gs = [e for e in pop if grade[e] == g]
            by_grade[g] = (len(gs), sum(left[e] for e in gs))
        rate = {g: (b / a if a else 0.0) for g, (a, b) in by_grade.items()}
        pass1 = rate["상"] > rate["중"] > rate["하"]
        pass2 = rate["상"] > base
        eq_res, _, _ = score_all(val, cands, {k: 1.0 for k in SIG})
        eq_scored = {e: r["score"] for e, r in eq_res.items() if r is not None}
        eq_grade, _, _, _ = assign_grades(eq_scored)
        eq_top = [e for e in eq_scored if eq_grade[e] == "상" and e in left]
        grading = {
            "base": base, "rate": rate, "by_grade": by_grade, "pass1": pass1, "pass2": pass2,
            "equal_weight_top": (len(eq_top), sum(left[e] for e in eq_top)),
        }
        grading_rows.append(["기본 비율 (점수 대상 중 90일 안 자발 퇴사)", f"{sum(left[e] for e in pop)} / {len(pop)}명", f"{base * 100:.1f}%"])
        for g in ("상", "중", "하"):
            a, b = by_grade[g]
            grading_rows.append([f"{g} 등급 퇴사율", f"{b} / {a}명", f"{rate[g] * 100:.1f}%"])
        grading_rows.append(["합격선 ① 상 > 중 > 하", "통과" if pass1 else "미통과", ""])
        grading_rows.append(["합격선 ② 상 퇴사율 > 기본 비율", "통과" if pass2 else "미통과", ""])
        a, b = grading["equal_weight_top"]
        grading_rows.append(["지금 무게(1.5·1.3·1.1)의 상", f"{by_grade['상'][1]} / {by_grade['상'][0]}명", "결과를 보고 갈아타지 않는다"])
        grading_rows.append(["「전부 같은 무게」 버전의 상", f"{b} / {a}명", "비교용"])
        grading_rows.append(["", "", ""])
        grading_rows.append(["신호", "기준 넘은 사람 중 퇴사", "넘은 사람 퇴사율 (기본 비율과 비교)"])
        for key, name, *_ in SIGNALS:
            crossed = [e for e in pop if key in scored[e]["crossed"]]
            if crossed:
                rr = sum(left[e] for e in crossed) / len(crossed)
                grading_rows.append([name, f"{sum(left[e] for e in crossed)} / {len(crossed)}명",
                                     f"{rr * 100:.1f}% (기본 {base * 100:.1f}%)"])
        a, b = by_grade["상"]
        line3 = (f"정답표로 맞춰 보니 상 {a}명 중 {b}명이 90일 안에 스스로 그만뒀습니다 "
                 f"(상 {rate['상'] * 100:.1f}% · 전체 {base * 100:.1f}%). "
                 f"합격선 ① {'통과' if pass1 else '미통과'} ② {'통과' if pass2 else '미통과'}.")
        if not (pass1 and pass2):
            line3 += " 이번 데이터에서는 신호가 약했습니다."
    else:
        grading_rows.append(["정답 없음, 채점 생략", "", ""])
        line3 = "정답표가 없어 채점은 하지 않았습니다."

    # 반례 (핸드북 4단계)
    few = sorted((e for e in top_set if len(scored[e]["crossed"]) <= len(scored[e]["judged"]) // 3),
                 key=lambda e: rank[e])[:3]
    extreme = []
    for e in scored:
        if grade[e] == "하":
            worst = max(scored[e]["judged"], key=lambda k: pos_by_sig[k][e])
            if pos_by_sig[worst][e] >= 0.98:
                extreme.append((e, worst))
    extreme = extreme[:3]

    c = {g: sum(1 for e in scored if grade[e] == g) for g in ("상", "중", "하")}
    summary_rows = [
        ["기준일", str(AS)],
        ["맞히려는 것", "기준일 다음 날부터 90일 안에 스스로 그만두는가"],
        ["점수 대상", f"기준일 재직자 중 휴직자를 뺀 사람 {N}명"],
        ["인원", f"전체 {total}명 = 상 {c['상']} + 중 {c['중']} + 하 {c['하']} + 미분류 {len(unclassified)}"],
        ["상 비율", f"상 {c['상']}명 / 전체 {total}명 ({c['상'] / total * 100:.1f}%) · 점수 받은 사람 {N}명"],
        ["지운 기록 (기준일 뒤)", ", ".join(f"{k} {v}건" for k, v in removed.items() if v)],
        ["가명 시작", alias_start],
        ["가명 번호", alias_note],
        *([["빠진 시트", "; ".join(f"{sh} (쓰는 신호: {', '.join(n)})" for sh, n in missing.items())]] if missing else []),
        ["요약 1", line1],
        ["요약 2", line2],
        ["요약 3", line3],
        ["반례: 상인데 넘은 신호가 적음", ", ".join(f"{alias[e]}({len(scored[e]['crossed'])}/{len(scored[e]['judged'])}개)" for e in few) or "없음"],
        ["반례: 하인데 한 신호가 회사 끝자락", ", ".join(f"{alias[e]}({SIG[k][1]})" for e, k in extreme) or "없음"],
        ["한계", "상·중·하를 인원 비율로 끊어서 회사 전체 위험이 올라도 상 인원은 그대로입니다."],
        ["한계", "신호와 무게는 사람이 정한 가설입니다. 나간 이유는 데이터에 없습니다."],
        ["한계", "점수는 기준일 이전 기록만으로 계산했습니다."],
    ]

    # 쓰기 → 검수 → 통과하면 이름 확정
    os.makedirs(out_dir, exist_ok=True)
    final_path = os.path.join(out_dir, f"퇴직위험_결과_{ym}.xlsx")
    alias_path = os.path.join(out_dir, f"가명표_{ym}.xlsx")
    fd, tmp_path = tempfile.mkstemp(suffix=".xlsx", dir=out_dir)
    os.close(fd)

    wb = Workbook()
    ws = wb.active
    ws.title = "요약"
    ws.append([FIXED_FIRST_LINE])
    ws["A1"].font = Font(bold=True)
    for row in summary_rows:
        ws.append(row)
    ws.column_dimensions["A"].width = 34
    ws.column_dimensions["B"].width = 110

    # 신호 12개와 무게 (대시보드 상세에 그대로 보여 준다)
    signal_rows = []
    for key, name, w, _, unit, _ in SIGNALS:
        judged = pos_by_sig.get(key, {})
        if key not in mean_by_sig:
            avg = "판정한 사람 없음"
        elif key == "promo_hold":
            avg = f"보류 {sum(1 for e in judged if val[e][key])}명"
        else:
            avg = f"{mean_by_sig[key]:.1f}{unit}"
        signal_rows.append([name, f"{GROUP[w]} · {w}", SIGNAL_DOC[key][0], SIGNAL_DOC[key][1], f"{len(judged)}명", avg])

    sheet_specs = [
        ("직원별", ["가명 번호", "본부", "팀", "고용형태", "점수(100점)", "순위", "상위 %", "등급", "미분류 사유",
                  "넘은 신호 수", "판정한 신호 수", "근거 1", "근거 2", "근거 3", "계약 종료"], emp_rows),
        ("조직별", ["본부", "팀", "인원", "상", "중", "하", "미분류", "상 비율(%)", "팀장이 상 등급"], org_rows),
        ("신호", ["신호", "묶음 · 무게", "나쁜 쪽", "재는 법", "판정한 사람", "회사 평균"], signal_rows),
        ("채점", ["항목", "값", "비고"], grading_rows),
    ]
    for title, header, rows in sheet_specs:
        s = wb.create_sheet(title)
        s.append(header)
        for cell in s[1]:
            cell.font = Font(bold=True)
        for row in rows:
            s.append(row)
        s.freeze_panes = "A2"
    wb.save(tmp_path)

    checks, warnings = verify(tmp_path, emps, total, N, k1, scored, grade, used_after)
    failed = [c for c in checks if not c["ok"]]
    if failed:
        os.remove(tmp_path)
        return 1, {"status": "failed", "checks": checks}
    os.replace(tmp_path, final_path)

    # 가명표: 나간 사람 번호도 남겨 다시 쓰지 않는다. 다음 달 hr-risk가 이 표를 이어 쓴다
    awb = Workbook()
    a = awb.active
    a.title = "가명표"
    a.append(["가명 번호", "사번", f"{AS} 재직"])
    for e, p in sorted(alias_all.items(), key=lambda t: t[1]):
        a.append([p, e, "예" if e in emps else ""])
    info = awb.create_sheet("정보")
    info.append(["가명 시작", alias_start])
    info.append(["이 표의 기준일", str(AS)])
    info.append(["안내", "다음 달 hr-risk가 이 표를 이어 써서 같은 사람에게 같은 번호를 준다. 지우거나 다른 폴더로 옮기면 번호가 새로 매겨진다. 사번이 들어 있으니 HR 컴퓨터에만 둔다."])
    awb.save(alias_path)

    return 0, {
        "status": "ok",
        "result_file": final_path,
        "alias_file": alias_path,
        "alias": {"start": alias_start, "from": os.path.basename(prev_alias) if prev_alias else None, "new": alias_new},
        "base_date": str(AS),
        "counts": {"전체": total, "점수 대상": N, "상": c["상"], "중": c["중"], "하": c["하"], "미분류": len(unclassified)},
        "top_ratio": f"{c['상'] / total * 100:.1f}%",
        "summary": [line1, line2, line3],
        "removed_after_base_date": removed,
        "missing_sheets": missing,
        "unclassified_reasons": {r: list(unclassified.values()).count(r) for r in sorted(set(unclassified.values()))},
        "checks": checks,
        "warnings": warnings,
    }


# ── 완료 조건 검사 (PLAN.md 완료 조건 1~7 + 경고) ────────────────────────
# 기준일·직원 시트 문제(멈춤 조건)는 여기 오기 전에 Stop으로 멈추므로 검수 숫자에 세지 않는다.
def verify(path, emps, total, N, k1, scored, grade, used_after):
    wb = load_workbook(path, read_only=True)
    names = wb.sheetnames
    checks = []
    add = lambda no, ok, msg: checks.append({"no": no, "ok": bool(ok), "check": msg})

    add(1, names == ["요약", "직원별", "조직별", "신호", "채점"], f"시트 5개: {names}")

    rows = list(wb["직원별"].iter_rows(values_only=True))[1:] if "직원별" in names else []
    g = [r[7] for r in rows]
    cnt = {x: g.count(x) for x in ("상", "중", "하")}
    unc = sum(1 for r in rows if r[8])
    add(2, len(rows) == total == cnt["상"] + cnt["중"] + cnt["하"] + unc,
        f"직원별 {len(rows)}행 = 재직자 {total} = 상 {cnt['상']} + 중 {cnt['중']} + 하 {cnt['하']} + 미분류 {unc}")

    tops = [e for e in scored if grade[e] == "상"]
    if k1 > 0:
        cut = sorted((scored[e]["score"] for e in scored), reverse=True)[k1 - 1]
        extra_ok = all(round(scored[e]["score"], 9) >= round(cut, 9) for e in tops)
    else:
        extra_ok = not tops
    add(3, len(tops) >= k1 and extra_ok, f"상 {len(tops)}명 (기준 ⌊{N}×0.1⌋={k1}, 경계 동점만 추가)")

    ids = set(emps)
    bad_header = re.compile(r"(이름|사번|name|employee_id)", re.I)
    leak = []
    for ws in wb.worksheets:
        for i, row in enumerate(ws.iter_rows(values_only=True)):
            for v in row:
                if v is None:
                    continue
                s = str(v).strip()
                if i == 0 and bad_header.search(s):
                    leak.append(f"{ws.title} 머리글 「{s}」")
                if s in ids or (isinstance(v, (int, float)) and str(int(v)) in ids and float(v).is_integer() and len(str(int(v))) >= 5):
                    leak.append(f"{ws.title} 값 사번 형식")
    add(4, not leak, "이름·사번 없음" if not leak else f"이름·사번 발견: {leak[:3]}")

    used_cols = {col for s in SIGNALS for _, col in s[5]}
    add(5, not (used_cols & EXCLUDED_COLUMNS), f"점수 입력 열에 제외 목록 없음 ({sorted(used_cols & EXCLUDED_COLUMNS) or '없음'})")
    add(6, used_after == 0, f"기준일 뒤 기록 사용 {used_after}건")
    first = wb["요약"]["A1"].value if "요약" in names else None
    add(7, first == FIXED_FIRST_LINE, f"요약 첫 줄: {first}")

    warnings = []
    for ws in wb.worksheets:
        for row in ws.iter_rows(values_only=True):
            for v in row:
                if isinstance(v, str) and v != FIXED_FIRST_LINE:
                    for w in FORBIDDEN_WORDS:
                        if w in v:
                            warnings.append(f"{ws.title}: 「{w}」 — {v[:40]}")
    wb.close()
    return checks, warnings


def main():
    ap = argparse.ArgumentParser(description="인사 데이터 엑셀로 퇴사 위험 순서(상/중/하)를 만든다")
    ap.add_argument("--input", required=True, help="인사 데이터 엑셀 경로")
    ap.add_argument("--out", default=".", help="결과를 저장할 폴더 (기본: 현재 폴더)")
    ap.add_argument("--alias", help="이어 쓸 지난 가명표 (기본: 저장 폴더에서 이번 달까지의 가장 최근 가명표)")
    args = ap.parse_args()
    for p in (args.input, args.alias):
        if p and not os.path.exists(p):
            print(json.dumps({"status": "stopped", "reason": f"파일이 없습니다: {p}"}, ensure_ascii=False))
            sys.exit(2)
    try:
        code, out = run(args.input, args.out, args.alias)
    except Stop as e:
        print(json.dumps({"status": "stopped", "reason": str(e)}, ensure_ascii=False))
        sys.exit(2)
    for c in out.get("checks", []):
        print(f"[{'PASS' if c['ok'] else 'FAIL'}] {c['no']}. {c['check']}")
    for w in out.get("warnings", []):
        print(f"[경고] {w}")
    for sh, names in out.get("missing_sheets", {}).items():
        print(f"[알림] 시트 없음: {sh} (이 시트를 쓰는 신호: {', '.join(names)})")
    print(json.dumps(out, ensure_ascii=False))
    sys.exit(code)


if __name__ == "__main__":
    main()
