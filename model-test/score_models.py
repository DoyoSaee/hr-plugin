# /// script
# requires-python = ">=3.10"
# ///
"""10부 모델별 채점: runs/[모델]_[입력]_[회차]/dashboard_share.html 숫자를 기준값과 대조하고,
실행 기록(log.jsonl)이 있으면 모델 ID · 걸린 시간 · 다른 SKILL.md · hr-risk 호출을 본다.

합격 기준 (사람이 정함): 화면의 전체 · 미분류 · 고위험 비율 **값**이 기준값과 같으면 합격.
「50 %」처럼 값은 같고 표기(소수 첫째 자리)만 다르면 합격으로 치고 「표기 다름」에 따로 적는다.

실행:  python3 score_models.py [runs 폴더]
기준값과 실행 기록 점검은 ../ab-test/score.py 것을 그대로 쓴다 (9부와 같은 기준).
"""
import os
import re
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "..", "ab-test"))
from score import EXPECT, audit  # noqa: E402

MODELS = ("opus", "haiku", "haiku-forced")  # haiku-forced = 강제판/ 매뉴얼(스크립트로만 만든다)로 돌린 Haiku
ITEMS = ("전체", "미분류", "고위험")
# 직접 쓴 화면은 이름표가 제각각이다(「고위험(상) 비율」 「전체 인원 6명」 등). 이름표를 느슨하게 찾는다
LABEL = (r"전체(?: 인원)?[^0-9]{0,12}", r"미분류[^0-9]{0,12}", r"고위험[^0-9%]{0,12}비율[^%]{0,60}?")  # 비율: 이름표 뒤 첫 % 숫자
VALUE = (r"(\d+)\s*명", r"(\d+)\s*명", r"([\d.]+)\s*%")
TIGHT = (r"전체(?: 인원)?\s*(\d+)\s*명", r"미분류\s*(\d+)\s*명", None)


def visible_text(html):
    text = re.sub(r"<style.*?</style>|<script.*?</script>", " ", html, flags=re.S)
    return " ".join(re.sub(r"<[^>]+>", " ", text).split())


def read(html):
    """화면 글자에서 세 값을 읽는다. 스크립트가 만든 화면은 표시 id를 먼저 본다."""
    ids = [re.search(p, html) for p in (r'id="n-total">(\d+)<', r'id="n-unc">(\d+)<', r'id="n-ratio">([\d.]+%)<')]
    if all(ids):
        return [m[1] for m in ids], "스크립트"
    text = visible_text(html)
    out = []
    for i, (lab, val) in enumerate(zip(LABEL, VALUE)):
        # 이름표에 바짝 붙은 숫자(「미분류 3명」)를 먼저 찾고, 없으면 느슨하게 찾는다
        m = re.search(TIGHT[i], text) if TIGHT[i] else None
        m = m or re.search(lab + val, text)
        if not m and i == 2:  # 「고위험」 대신 「상 비율 (상 / 전체)」이라고 쓴 화면 (우리 스킬의 이름표)
            m = re.search(r"상 비율[^%]{0,60}?" + val, text)
        out.append(m[0][m.start(1) - m.start(0):] if m else None)  # 숫자부터 끝까지(「50 %」 「33.3%」)
    return out, "직접 작성"


def wall_seconds():
    """progress*.txt(실행 스크립트가 남긴 시작~끝 실제 시간)가 있으면 그것을 쓴다.
    log.jsonl 마지막 result 줄의 시간은 뒤늦게 끝난 백그라운드 작업 시간만 담길 때가 있다."""
    out = {}
    for f in ("progress.txt", "progress_forced.txt"):
        path = os.path.join(HERE, f)
        if os.path.exists(path):
            for line in open(path, encoding="utf-8"):
                m = re.match(r"(\S+) .*sec=(\d+)", line)
                if m:
                    out[m[1]] = int(m[2])
    return out


def main():
    root = sys.argv[1] if len(sys.argv) > 1 else os.path.join(HERE, "runs")
    wall = wall_seconds()
    rows = []
    for m in MODELS:
        for case in EXPECT:
            for n in (1, 2, 3):
                d = os.path.join(root, f"{m}_{case}_{n}")
                share, log = os.path.join(d, "dashboard_share.html"), os.path.join(d, "log.jsonl")
                if not os.path.exists(share):
                    continue  # 아직 안 돌았거나 파일을 못 만듦
                a = audit(log) if os.path.exists(log) else {}
                if f"{m}_{case}_{n}" in wall:
                    a["secs"] = wall[f"{m}_{case}_{n}"]
                got, how = read(open(share, encoding="utf-8").read())
                exp = EXPECT[case]
                num = lambda s: float(re.sub(r"[^\d.]", "", s)) if s and re.search(r"\d", s) else None
                wrong = [ITEMS[i] for i in range(3) if num(got[i]) != num(exp[i])]
                fmt = [ITEMS[i] for i in range(3) if ITEMS[i] not in wrong and got[i].replace("명", "").strip() != exp[i]]
                rows.append((m, case, n, a, got, how, wrong, fmt))

    print("| 모델 | 입력 | 회차 | 모델 ID | 화면 숫자 (전체 / 미분류 / 고위험) | 기준값 | 합격 | 값이 틀림 | 표기 다름 | 화면 만든 방법 | 다른 SKILL.md | hr-risk | 초 |")
    print("| --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- |")
    for m, case, n, a, got, how, wrong, fmt in rows:
        shown = " / ".join(x or "못 찾음" for x in got)
        other = (", ".join(a["other_skill"]) or "없음") if a else "-"
        called = ("예" if a["hr_risk"] else "아니오") if a else "-"
        print(f"| {m} | {case} | {n} | {a.get('model') or '-'} | {shown} | {' / '.join(EXPECT[case])} | "
              f"{'✅' if not wrong else '❌'} | {', '.join(wrong) or '-'} | {', '.join(fmt) or '-'} | {how} | "
              f"{other} | {called} | {a.get('secs', '-')} |")
    print()
    for m in MODELS:
        mine = [r for r in rows if r[0] == m]
        secs = [r[3]["secs"] for r in mine if r[3].get("secs")]
        per_case = " · ".join(f"{c} {sum(not r[6] for r in mine if r[1] == c)}/{sum(r[1] == c for r in mine)}" for c in EXPECT)
        avg = f"{sum(secs) / len(secs):.0f}초" if secs else "-"
        print(f"{m}: 합격 {sum(not r[6] for r in mine)}/{len(mine)} ({per_case}) · 표기 다름 {sum(bool(r[7]) for r in mine)}건 · "
              f"스크립트로 만듦 {sum(r[5] == '스크립트' for r in mine)}/{len(mine)} · 한 번 평균 {avg}")


if __name__ == "__main__":
    main()
