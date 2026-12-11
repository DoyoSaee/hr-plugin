# /// script
# requires-python = ">=3.10"
# dependencies = ["openpyxl>=3.1"]
# ///
"""make-dashboard: 퇴직위험_결과_YYYYMM.xlsx → dashboard_YYYYMM.html + dashboard_share_YYYYMM.html

DASHBOARD_PLAN.md를 코드로 옮긴 것이다. 대시보드는 보여주기만 한다. 점수와 등급은 다시 계산하지 않는다.

실행:  uv run make_dashboard.py --result <결과.xlsx> [--source <같은 달 원본.xlsx>] [--out <폴더>]
종료 코드: 0 만듦 / 1 검수 실패라 안 만듦 / 2 입력 문제로 멈춤
마지막 줄에 실행 요약 JSON 한 줄을 출력한다.
"""
from __future__ import annotations

import argparse
import html
import json
import os
import re
import sys
from collections import defaultdict
from datetime import date, datetime, timedelta

from openpyxl import load_workbook

HERE = os.path.dirname(os.path.abspath(__file__))
TEMPLATE = os.path.join(HERE, "..", "assets", "dashboard_template.html")
FIXED_LINE = "점수는 HR이 먼저 볼 순서이며 퇴사 확률이 아니다."
FORBIDDEN_WORDS = ["확률", "위험합니다", "곧 그만", "때문", "면담하세요"]   # 표시만
EXCEL_EPOCH = date(1899, 12, 30)


class Stop(Exception):
    pass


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
    return date(int(m[1]), int(m[2]), int(m[3])) if m else None


def to_float(v):
    try:
        return None if v is None or v == "" else float(v)
    except (TypeError, ValueError):
        return None


def months_back(d, n):
    y, m = d.year, d.month - (n - 1)
    while m <= 0:
        m += 12
        y -= 1
    return date(y, m, 1)


def mk(d):
    return f"{d.year:04d}-{d.month:02d}"


def sheet_rows(wb, name):
    if name not in wb.sheetnames:
        return None
    it = wb[name].iter_rows(values_only=True)
    try:
        header = [str(h).strip() if h is not None else "" for h in next(it)]
    except StopIteration:
        return []
    return [dict(zip(header, r)) for r in it if any(c is not None for c in r)]


# ── 결과 엑셀 읽기 ───────────────────────────────────────────────────────
def read_result(path):
    wb = load_workbook(path, read_only=True, data_only=True)
    need = ["요약", "직원별", "조직별"]
    missing = [s for s in need if s not in wb.sheetnames]
    if missing:
        raise Stop(f"결과 엑셀에 {missing} 시트가 없습니다. hr-risk가 만든 퇴직위험_결과 파일인지 확인해 주세요.")
    summary = [r for r in wb["요약"].iter_rows(values_only=True)]
    kv = [(str(r[0]), "" if len(r) < 2 or r[1] is None else str(r[1])) for r in summary[1:] if r and r[0]]
    base = next((to_date(v) for k, v in kv if k == "기준일"), None)
    if base is None:
        raise Stop("결과 엑셀 「요약」 시트에 기준일이 없습니다.")
    emps = sheet_rows(wb, "직원별")
    teams = sheet_rows(wb, "조직별")
    grading = [list(r) for r in wb["채점"].iter_rows(values_only=True)] if "채점" in wb.sheetnames else []
    # 신호 12개와 무게 (v0.1.1부터 결과에 들어감. 옛 결과에는 없을 수 있다)
    signals = [list(r) for r in wb["신호"].iter_rows(values_only=True)] if "신호" in wb.sheetnames else None
    wb.close()
    return base, kv, emps, teams, grading, signals


# ── 원본에서 팀 단위 표시용 집계 (점수 계산 아님) ───────────────────────────
def read_source(path, base):
    wb = load_workbook(path, read_only=True, data_only=True)
    ov = sheet_rows(wb, "개요") or []
    src_base = next((to_date(list(r.values())[1]) for r in ov if list(r.values()) and str(list(r.values())[0]).strip() == "기준일"), None)
    if src_base is None:
        emp = sheet_rows(wb, "v_employees_current") or []
        dates = {to_date(e.get("as_of")) for e in emp}
        src_base = dates.pop() if len(dates) == 1 else None
    if src_base != base:
        wb.close()
        raise Stop(f"결과 엑셀의 기준일({base})과 원본의 기준일({src_base})이 다릅니다. 다른 달 자료를 섞지 않도록 만들지 않고 멈춥니다.")
    emp = sheet_rows(wb, "v_employees_current") or []
    team_of = {str(e["employee_id"]): (e.get("division_name"), e.get("org_unit_name")) for e in emp}
    names = {str(e.get("name")) for e in (sheet_rows(wb, "hr_employees") or emp) if e.get("name")}
    ids = set(team_of)
    w3, w12, m3 = months_back(base, 3), months_back(base, 12), {mk(months_back(base, k)) for k in (1, 2, 3)}
    per = defaultdict(lambda: defaultdict(list))     # metric -> team -> [values per person]
    att = [r for r in (sheet_rows(wb, "v_attendance_monthly") or []) if str(r.get("pay_month", ""))[:7] <= mk(base)]
    monthly = defaultdict(lambda: defaultdict(list))  # team -> month -> overtime values
    ppl3 = defaultdict(lambda: {"ot": [], "la": 0.0})
    for r in att:
        eid, pm = str(r.get("employee_id")), str(r.get("pay_month"))[:7]
        if eid not in ids:
            continue
        ot = to_float(r.get("overtime_hours")) or 0.0
        monthly[team_of[eid]][pm].append(ot)
        if pm in m3:
            ppl3[eid]["ot"].append(ot)
            ppl3[eid]["la"] += (to_float(r.get("late_count")) or 0) + (to_float(r.get("absent_days")) or 0)
    for eid, v in ppl3.items():
        if v["ot"]:
            per["ot"][team_of[eid]].append(sum(v["ot"]) / len(v["ot"]))
            per["la"][team_of[eid]].append(v["la"])
    leave = defaultdict(float)
    for r in sheet_rows(wb, "hr_leave_requests") or []:
        d = to_date(r.get("start_date"))
        if str(r.get("leave_type")) == "연차" and str(r.get("status")) == "승인" and d and w3 <= d <= base:
            leave[str(r.get("employee_id"))] += to_float(r.get("requested_days")) or 0
    train = defaultdict(int)
    for r in sheet_rows(wb, "hr_training_enrollments") or []:
        d = to_date(r.get("completed_at"))
        if str(r.get("status")) == "수료" and d and w12 <= d <= base:
            train[str(r.get("employee_id"))] += 1
    raise_pct = {}
    for r in sorted(sheet_rows(wb, "hr_compensation_history") or [], key=lambda r: to_date(r.get("effective_from")) or date.min):
        d = to_date(r.get("effective_from"))
        if str(r.get("change_reason")) == "정기인상" and d and d <= base and to_float(r.get("change_pct")) is not None:
            raise_pct[str(r.get("employee_id"))] = to_float(r.get("change_pct"))
    surveys = sorted((r for r in sheet_rows(wb, "hr_surveys") or [] if (to_date(r.get("closed_at")) or date.max) <= base), key=lambda r: to_date(r["closed_at"]))
    survey = defaultdict(list)
    if surveys:
        sv = surveys[-1]["survey_id"]
        likert = {q["question_id"] for q in sheet_rows(wb, "hr_survey_questions") or [] if q.get("survey_id") == sv and str(q.get("scale")) == "likert5"}
        answered = {r["response_id"] for r in sheet_rows(wb, "hr_survey_responses") or [] if r.get("survey_id") == sv and str(r.get("status")) == "응답"}
        for a in sheet_rows(wb, "hr_survey_answers") or []:
            if a.get("response_id") in answered and a.get("question_id") in likert and to_float(a.get("value")) is not None:
                survey[str(a.get("employee_id"))].append(to_float(a.get("value")))
    wb.close()
    for eid in ids:
        t = team_of[eid]
        per["leave"][t].append(leave.get(eid, 0.0))
        per["train"][t].append(float(train.get(eid, 0)))
        if eid in raise_pct:
            per["raise"][t].append(raise_pct[eid])
        if survey.get(eid):
            per["survey"][t].append(sum(survey[eid]) / len(survey[eid]))

    metrics = [("ot", "최근 3개월 월평균 야근", "high", "h"), ("la", "최근 3개월 지각·결근", "high", "회"),
               ("leave", "최근 3개월 연차", "high", "일"), ("survey", "최근 설문 점수", "low", "점"),
               ("raise", "마지막 인상률", "low", "%"), ("train", "최근 12개월 교육", "low", "건")]
    teams = sorted({t for t in team_of.values()}, key=lambda t: (str(t[0]), str(t[1])))
    avg = {k: {t: round(sum(v) / len(v), 1) for t, v in per[k].items() if v} for k, *_ in metrics}
    heat_teams = []
    for t in teams:
        values, badness = [], []
        for k, _, bad, _ in metrics:
            v = avg[k].get(t)
            col = [x for x in avg[k].values()]
            lo, hi = (min(col), max(col)) if col else (0, 0)
            b = None if v is None or hi == lo else ((v - lo) / (hi - lo) if bad == "high" else (hi - v) / (hi - lo))
            values.append(v)
            badness.append(None if b is None else round(b, 3))
        heat_teams.append({"div": t[0], "team": t[1], "values": values, "badness": badness})
    heat = {"metrics": [{"name": n, "bad": b, "unit": u} for _, n, b, u in metrics], "teams": heat_teams}

    months = sorted({m for t in monthly for m in monthly[t]})
    company = []
    for m in months:
        vals = [v for t in monthly for v in monthly[t].get(m, [])]
        company.append(round(sum(vals) / len(vals), 1) if vals else None)
    trend_teams = [{"div": t[0], "team": t[1], "values": [round(sum(monthly[t][m]) / len(monthly[t][m]), 1) if monthly[t].get(m) else None for m in months]} for t in teams]
    trend = {"months": months, "company": company, "teams": trend_teams} if months else None
    return heat, trend, ids, names


# ── 공유용: 팀별 요약 숫자만 (스크립트 없이 보이는 정적 HTML) ─────────────────
def share_html(base, counts, teams):
    e = html.escape
    total, top = counts["전체"], counts["상"]
    pct = f"{top / total * 100:.1f}" if total else "0.0"
    rows = []
    for t in sorted(teams, key=lambda t: (str(t["div"]), str(t["team"]))):
        n = t["n"] or 1
        bar = "".join(f'<i style="width:{t[g] / n * 100:.1f}%;background:{c}"></i>' for g, c in
                      (("상", "#c2410c"), ("중", "#b7791f"), ("하", "#c5cedb"), ("미분류", "#8f97a3")) if t[g])
        rows.append(f"<tr><td>{e(str(t['div']))}</td><td>{e(str(t['team']))}</td><td class=n>{t['n']}</td>"
                    f"<td><div class=stack>{bar}</div></td><td class=n>{t['상']}</td><td class=n>{t['중']}</td>"
                    f"<td class=n>{t['하']}</td><td class=n>{t['미분류']}</td><td class=n>{t['상'] / n * 100:.1f}%</td></tr>")
    return f"""<!doctype html>
<html lang="ko"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">
<title>퇴사 위험 요약 (공유용)</title>
<style>
body{{margin:0;background:#f6f7f9;color:#1d2330;font:14px/1.55 -apple-system,BlinkMacSystemFont,"Apple SD Gothic Neo","Malgun Gothic",sans-serif}}
main{{max-width:960px;margin:0 auto;padding:24px}}
h1{{font-size:20px;margin:0 0 4px}} .sub{{color:#5d6675;font-size:13px}}
.card{{background:#fff;border:1px solid #e3e6eb;border-radius:10px;padding:16px 18px;margin-top:16px}}
.tiles{{display:grid;grid-template-columns:repeat(5,1fr);gap:10px}} .tile{{border:1px solid #e3e6eb;border-radius:8px;padding:10px 12px}}
.tile .k{{font-size:12px;color:#5d6675}} .tile .v{{font-size:22px;font-weight:700}}
table{{border-collapse:collapse;width:100%;font-size:13px}} th{{font-size:12px;color:#5d6675;text-align:left;padding:7px 8px;border-bottom:1px solid #e3e6eb}}
td{{padding:7px 8px;border-bottom:1px solid #e3e6eb}} td.n{{text-align:right;font-variant-numeric:tabular-nums}}
.stack{{display:flex;height:12px;border-radius:3px;overflow:hidden;background:#f0f2f5;min-width:140px}} .stack i{{display:block;height:100%}}
.note{{color:#5d6675;font-size:12.5px;margin-top:10px}} .tbl{{overflow-x:auto}}
@media (max-width:700px){{.tiles{{grid-template-columns:repeat(3,1fr)}} main{{padding:16px}}}}
</style></head><body><main>
<h1>퇴사 위험 요약 (공유용)</h1>
<div class="sub">기준일 {e(str(base))} · 팀별 요약 숫자만 담았습니다. 직원 개인 정보는 없습니다.</div>
<div class="card">
<div class="tiles">
<div class="tile"><div class="k">전체</div><div class="v" id="n-total">{total}</div></div>
<div class="tile"><div class="k">상 등급</div><div class="v" id="n-top">{top}</div></div>
<div class="tile"><div class="k">중 등급</div><div class="v" id="n-mid">{counts['중']}</div></div>
<div class="tile"><div class="k">하 등급</div><div class="v" id="n-low">{counts['하']}</div></div>
<div class="tile"><div class="k">미분류</div><div class="v" id="n-unc">{counts['미분류']}</div></div>
</div>
<p>상 {top}명 / 전체 {total}명 (<b id="n-ratio">{pct}%</b>) · 점수 받은 사람 {total - counts['미분류']}명</p>
<p class="note">{e(FIXED_LINE)} 등급은 인원 비율(상 10% · 중 20% · 하 70%)로 나눴습니다. 미분류(휴직 등)도 전체 인원에 넣었습니다.</p>
</div>
<div class="card"><div class="tbl"><table>
<thead><tr><th>본부</th><th>팀</th><th>인원</th><th>구성 (상 · 중 · 하 · 미분류)</th><th>상</th><th>중</th><th>하</th><th>미분류</th><th>상 비율</th></tr></thead>
<tbody>{''.join(rows)}</tbody></table></div></div>
</main></body></html>"""


def run(result_path, source_path, out_dir):
    base, kv, emp_rows, team_rows, grading, signals = read_result(result_path)
    heat = trend = None
    src_ids, src_names = set(), set()
    heat_reason = "원본 데이터 없음: 같은 달 원본 인사 데이터 엑셀을 함께 넣으면 팀별 지표를 보여 줍니다."
    trend_reason = "원본 데이터 없음: 월별 근태 시트가 있는 원본 인사 데이터 엑셀이 필요합니다."
    if source_path:
        heat, trend, src_ids, src_names = read_source(source_path, base)
        if trend is None:
            trend_reason = "원본에 월별 근태 기록이 없어 그릴 수 없습니다."

    employees = []
    for r in emp_rows:
        employees.append({
            "id": r.get("가명 번호"), "div": r.get("본부"), "team": r.get("팀"),
            "grade": r.get("등급") or "", "unclassified": r.get("미분류 사유") or "",
            "score": r.get("점수(100점)"), "rank": r.get("순위"), "top": r.get("상위 %"),
            "crossed": r.get("넘은 신호 수"), "judged": r.get("판정한 신호 수"),
            "reasons": [x for x in (r.get("근거 1"), r.get("근거 2"), r.get("근거 3")) if x],
            "contract": r.get("계약 종료") or "",
        })
    counts = {"전체": len(employees)}
    for g in ("상", "중", "하"):
        counts[g] = sum(1 for e in employees if e["grade"] == g)
    counts["미분류"] = sum(1 for e in employees if not e["grade"])
    teams = []
    for t in team_rows:
        teams.append({"div": t.get("본부"), "team": t.get("팀"), "leader_top": t.get("팀장이 상 등급")})
    team_counts = defaultdict(lambda: {"상": 0, "중": 0, "하": 0, "미분류": 0, "n": 0})
    for e in employees:
        tc = team_counts[(e["div"], e["team"])]
        tc["n"] += 1
        tc[e["grade"] or "미분류"] += 1
    share_teams = [{"div": k[0], "team": k[1], **v} for k, v in team_counts.items()]
    if trend:
        ratio = {(t["div"], t["team"]): round(v["상"] / v["n"] * 100, 1) for t in share_teams for v in [t]}
        for t in trend["teams"]:
            t["top_ratio"] = ratio.get((t["div"], t["team"]), 0.0)

    summary = [v for k, v in kv if k.startswith("요약")]
    notes = [(k, v) for k, v in kv if k.startswith("반례") or k == "한계" or k.startswith("지운 기록") or k == "빠진 시트"]
    data = {
        "meta": {"base_date": str(base), "result_file": os.path.basename(result_path),
                 "source_file": os.path.basename(source_path) if source_path else "",
                 # 가명 번호가 같은 사람을 가리키는 묶음. 같은 묶음이면 HR 메모를 달이 바뀌어도 이어 쓴다
                 "alias_start": next((v for k, v in kv if k == "가명 시작"), "")},
        "summary": summary, "employees": employees, "teams": teams,
        "heat": heat, "heat_reason": heat_reason, "trend": trend, "trend_reason": trend_reason,
        "signals": [[("" if v is None else str(v)) for v in r] for r in signals] if signals else None,
        "signals_reason": "결과 엑셀에 「신호」 시트가 없습니다. hr-risk 0.1.1 이후 버전으로 다시 만들면 나옵니다.",
        "grading": [[("" if v is None else str(v)) for v in r] for r in grading], "notes": notes,
    }
    with open(TEMPLATE, encoding="utf-8") as f:
        tpl = f.read()
    blob = json.dumps(data, ensure_ascii=False).replace("</", "<\\/")
    dash = tpl.replace("__DATA__", blob)
    share = share_html(base, counts, share_teams)

    checks, warnings = verify(dash, share, data, counts, src_ids, src_names)
    if [c for c in checks if not c["ok"]]:
        return 1, {"status": "failed", "checks": checks}
    os.makedirs(out_dir, exist_ok=True)
    ym = f"{base.year:04d}{base.month:02d}"     # 달마다 따로 남긴다 (지난달 화면을 덮어쓰지 않게)
    dash_path = os.path.join(out_dir, f"dashboard_{ym}.html")
    share_path = os.path.join(out_dir, f"dashboard_share_{ym}.html")
    with open(dash_path, "w", encoding="utf-8") as f:
        f.write(dash)
    with open(share_path, "w", encoding="utf-8") as f:
        f.write(share)
    checks.insert(0, {"no": 1, "ok": os.path.exists(dash_path) and os.path.exists(share_path), "check": "두 파일 만듦"})
    return 0, {"status": "ok", "dashboard": dash_path, "share": share_path, "base_date": str(base),
               "counts": counts, "top_ratio": f"{counts['상'] / counts['전체'] * 100:.1f}%" if counts["전체"] else "0.0%",
               "source_used": bool(source_path), "checks": checks, "warnings": warnings}


# ── 완료 조건 검사 (DASHBOARD_PLAN.md 1~6 + 경고) ────────────────────────
# 기준일이 다른 원본은 여기 오기 전에 Stop으로 멈추므로 검수 숫자에 세지 않는다.
def verify(dash, share, data, counts, src_ids, src_names):
    checks = []
    add = lambda no, ok, msg: checks.append({"no": no, "ok": bool(ok), "check": msg})
    total = len(data["employees"])
    unc = sum(1 for e in data["employees"] if not e["grade"])
    pct = f"{counts['상'] / total * 100:.1f}%" if total else "0.0%"
    got = (re.search(r'id="n-total">(\d+)<', share), re.search(r'id="n-unc">(\d+)<', share), re.search(r'id="n-ratio">([\d.]+%)<', share))
    vals = tuple(m[1] if m else None for m in got)
    add(2, vals == (str(total), str(unc), pct), f"전체 {vals[0]} / 미분류 {vals[1]} / 상 비율 {vals[2]} (기대 {total} / {unc} / {pct})")

    leaks = []
    for name, text in (("dashboard.html", dash), ("dashboard_share.html", share)):
        for i in src_ids:
            if re.search(rf"(?<!\d){re.escape(i)}(?!\d)", text):
                leaks.append(f"{name}: 사번")
                break
        for n in src_names:
            if len(n) >= 2 and n in text:
                leaks.append(f"{name}: 이름")
                break
        if re.search(r"(employee_id|사번)", text):
            leaks.append(f"{name}: 사번 열 이름")
    add(3, not leaks, "이름·사번 없음" + ("" if src_ids else " (원본이 없어 열 이름만 확인)") if not leaks else f"발견: {leaks}")
    add(4, not re.search(r"P-\d{3}", share) and "<script" not in share, "공유용에 가명 번호·개인 행·스크립트 없음")
    ext = re.findall(r"""(?:src|href)\s*=\s*["']?https?:|url\(\s*["']?https?:|@import""", dash + share)
    add(5, not ext, f"외부 주소로 불러오는 것 {len(ext)}건")
    add(6, FIXED_LINE in dash and FIXED_LINE in share, f"두 화면 위에 고정 문장 「{FIXED_LINE}」")

    warnings = []
    texts = data["summary"] + [r for e in data["employees"] for r in e["reasons"]] + [v for _, v in data["notes"]]
    texts += re.findall(r">([^<>]+)<", share)
    for t in texts:
        t = str(t).replace(FIXED_LINE, "")
        for w in FORBIDDEN_WORDS:
            if w in t:
                warnings.append(f"「{w}」 — {t.strip()[:40]}")
    return checks, warnings


def main():
    ap = argparse.ArgumentParser(description="hr-risk 결과 엑셀로 대시보드 HTML 두 개를 만든다")
    ap.add_argument("--result", required=True, help="퇴직위험_결과_YYYYMM.xlsx")
    ap.add_argument("--source", help="같은 달 원본 인사 데이터 엑셀 (선택)")
    ap.add_argument("--out", default=".", help="저장할 폴더")
    a = ap.parse_args()
    for p in (a.result, a.source):
        if p and not os.path.exists(p):
            print(json.dumps({"status": "stopped", "reason": f"파일이 없습니다: {p}"}, ensure_ascii=False))
            sys.exit(2)
    try:
        code, out = run(a.result, a.source, a.out)
    except Stop as e:
        print(json.dumps({"status": "stopped", "reason": str(e)}, ensure_ascii=False))
        sys.exit(2)
    for c in sorted(out.get("checks", []), key=lambda c: c["no"]):
        print(f"[{'PASS' if c['ok'] else 'FAIL'}] {c['no']}. {c['check']}")
    for w in out.get("warnings", []):
        print(f"[경고] {w}")
    print(json.dumps(out, ensure_ascii=False))
    sys.exit(code)


if __name__ == "__main__":
    main()
