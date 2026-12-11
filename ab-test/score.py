# /// script
# requires-python = ">=3.10"
# ///
"""9부 A/B 채점: 결과 폴더의 dashboard_share.html 숫자를 기준값과 대조하고, 실행 기록을 점검한다.

실행:  python3 score.py <결과 폴더>   (결과 폴더 안에 T1_A_1/ 같은 폴더마다 dashboard_share.html · log.jsonl,
       또는 results/처럼 T1_A_1.html 파일만. 이때는 실행 기록 칸이 비어 나온다)
기준값 계산 (핸드북 9-4): 전체 = 입력 행 수, 미분류 = 빈 등급 수, 고위험 = 상 ÷ 전체 × 100 (소수 첫째 자리)
"""
import hashlib
import json
import os
import re
import sys

EXPECT = {"T1": ("4", "0", "50.0%"), "T2": ("6", "2", "33.3%"), "T3": ("3", "3", "0.0%")}


def numbers(html):
    """정적 HTML에서 전체 · 미분류 · 고위험 비율을 읽는다.
    스킬 스크립트가 만든 화면은 표시 id로 읽고, 대화가 직접 쓴 화면은 보이는 글자에서 읽는다."""
    get = lambda pat, s: (m[1] if (m := re.search(pat, s)) else None)
    by_id = (get(r'id="n-total">(\d+)<', html), get(r'id="n-unc">(\d+)<', html), get(r'id="n-ratio">([\d.]+%)<', html))
    if all(by_id):
        return by_id, "스크립트"
    text = re.sub(r"<style.*?</style>|<script.*?</script>", " ", html, flags=re.S)
    text = " ".join(re.sub(r"<[^>]+>", " ", text).split())
    return (get(r"전체(?: 인원)?\s*(\d+)\s*명", text), get(r"미분류\s*(\d+)\s*명", text),
            get(r"고위험 비율[^0-9]*([\d.]+%)", text)), "직접 작성"


def audit(log_path, run_skill_hint="/.claude/skills/make_dashboard/"):
    """실행 기록에서 쓴 도구, 읽은 파일, 다른 SKILL.md를 읽었는지, hr-risk를 불렀는지 본다."""
    tools, reads, other_skill, hr_risk, model, cost, secs = [], [], [], False, None, None, None
    for line in open(log_path, encoding="utf-8"):
        try:
            d = json.loads(line)
        except json.JSONDecodeError:
            continue
        if d.get("type") == "system" and d.get("subtype") == "init":
            model = d.get("model")
        if d.get("type") == "result":
            cost, secs = d.get("total_cost_usd"), round((d.get("duration_ms") or 0) / 1000)
        msg = d.get("message")
        content = msg.get("content") if isinstance(msg, dict) else None
        if not isinstance(content, list):
            continue
        for b in content:
            if not isinstance(b, dict) or b.get("type") != "tool_use":
                continue
            name, inp = b.get("name"), b.get("input") or {}
            tools.append(name)
            text = json.dumps(inp, ensure_ascii=False)
            if "hr-risk" in text or "hr_risk" in text:
                hr_risk = True
            if name == "Read":
                path = inp.get("file_path", "")
                reads.append(os.path.basename(path))
                # 실제로 연 SKILL.md 중 이번 실행 폴더의 것이 아닌 것만 센다 (찾아보기만 한 것은 세지 않는다)
                if path.endswith("SKILL.md") and run_skill_hint not in path:
                    other_skill.append(path)
    return {"model": model, "cost": cost, "secs": secs, "tools": len(tools), "reads": reads,
            "other_skill": sorted(set(other_skill)), "hr_risk": hr_risk}


def main():
    root = sys.argv[1]
    rows, digests = [], {}
    for case in ("T1", "T2", "T3"):
        for v in ("A", "B"):
            for n in (1, 2, 3):
                d = os.path.join(root, f"{case}_{v}_{n}")
                share = os.path.join(d, "dashboard_share.html")
                if not os.path.exists(share):
                    share = d + ".html"  # results/처럼 T1_A_1.html로 모아 둔 경우
                if not os.path.exists(share):
                    rows.append((case, v, n, None, False, None, "-"))
                    continue
                html = open(share, encoding="utf-8").read()
                got, how = numbers(html)
                digests[(case, v, n)] = hashlib.md5(html.encode()).hexdigest()
                a = audit(os.path.join(d, "log.jsonl")) if os.path.exists(os.path.join(d, "log.jsonl")) else {}
                rows.append((case, v, n, got, got == EXPECT[case], a, how))
    print("| 케이스 | 판 | 회차 | 전체 / 미분류 / 고위험 | 기준값 | 통과 | 화면 만든 방법 | 다른 SKILL.md 읽음 | hr-risk 부름 | 초 |")
    print("| --- | --- | --- | --- | --- | --- | --- | --- | --- | --- |")
    for case, v, n, got, ok, a, how in rows:
        shown = " / ".join(x or "-" for x in got) if got else "파일 없음"
        a = a or {}  # 실행 기록이 없으면 기록 칸은 「-」
        other = (", ".join(a["other_skill"]) or "없음") if a else "-"
        called = ("예" if a["hr_risk"] else "아니오") if a else "-"
        print(f"| {case} | {v} | {n} | {shown} | {' / '.join(EXPECT[case])} | {'✅' if ok else '❌'} | {how} | "
              f"{other} | {called} | {a.get('secs', '-')} |")
    print()
    for case in ("T1", "T2", "T3"):
        a_ok = [r[4] for r in rows if r[0] == case and r[1] == "A"]
        b_ok = [r[4] for r in rows if r[0] == case and r[1] == "B"]
        verdict = "동점" if all(a_ok) and all(b_ok) else ("B승" if all(b_ok) and not all(a_ok) else
                  ("A승" if all(a_ok) and not all(b_ok) else "보류"))
        same = all(digests.get((case, "A", n)) == digests.get((case, "B", n)) for n in (1, 2, 3))
        print(f"{case}: A {sum(a_ok)}/3 · B {sum(b_ok)}/3 → {verdict} · A와 B 파일이 회차마다 글자까지 같음: {'예' if same else '아니오'}")
    models = sorted({(r[5] or {}).get("model") for r in rows if r[5]})
    print("모델:", ", ".join(m for m in models if m))


if __name__ == "__main__":
    main()
