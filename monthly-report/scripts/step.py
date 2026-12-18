"""월간 보고 단계 실행기. 2주차 스크립트를 돌리고 계약 JSON까지 쓴다.
숫자를 모델이 옮겨 적지 않게 해서, 틀릴 일과 토큰을 같이 줄인다.

  python3 step.py analyst   <원본.xlsx> <결과 폴더>   → 결과 엑셀 · 요약3줄 · 01_analyst.json
  python3 step.py dashboard <원본.xlsx> <결과 폴더>   → dashboard.html · dashboard_share.html · 02_dashboard.json

마지막 줄은 한 줄 JSON이다. 종료 코드 0 정상, 2 멈춤(스크립트가 멈췄거나 숫자가 안 맞음).
"""
import json
import os
import subprocess
import sys

PLUGIN = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
HR_RISK = os.path.join(PLUGIN, "hr-risk", "scripts", "hr_risk.py")
DASH = os.path.join(PLUGIN, "make_dashboard", "scripts", "make_dashboard.py")
KEYS = ("total", "high", "mid", "low", "unclassified")


def stop(step, reason):
    print(json.dumps({"status": "stopped", "step": step, "reason": reason}, ensure_ascii=False))
    sys.exit(2)


def run(step, script, *args):
    p = subprocess.run(["uv", "run", "-q", script, *args], capture_output=True, text=True)
    lines = p.stdout.strip().splitlines()
    try:
        out = json.loads(lines[-1])
    except (IndexError, json.JSONDecodeError):
        stop(step, (p.stderr or p.stdout)[-500:])
    if p.returncode != 0 or out.get("status") != "ok":
        fails = [c["check"] for c in out.get("checks", []) if not c.get("ok")]
        stop(step, out.get("reason") or fails)
    return out


def counts(c):
    return {"total": c["전체"], "high": c["상"], "mid": c["중"], "low": c["하"], "unclassified": c["미분류"]}


def dump(path, obj):
    with open(path, "w", encoding="utf-8") as f:
        json.dump(obj, f, ensure_ascii=False)


def analyst(src, run_dir):
    os.makedirs(run_dir, exist_ok=True)
    out = run("analyst", HR_RISK, "--input", src, "--out", run_dir)
    result = os.path.abspath(out["result_file"])
    ym = os.path.basename(result).rsplit("_", 1)[-1].split(".")[0]
    summary = os.path.join(os.path.abspath(run_dir), f"요약3줄_{ym}.txt")
    with open(summary, "w", encoding="utf-8") as f:
        f.write("\n".join(out["summary"]) + "\n")
    a = {"as_of": out["base_date"], **counts(out["counts"]),
         "result_file": result, "summary_file": summary, "label_sheet_used": False}
    dump(os.path.join(run_dir, "01_analyst.json"), a)
    # 특이사항 판단 재료는 답에만 싣고 계약 파일에는 넣지 않는다
    return {**a, "warnings": out["warnings"], "missing_sheets": out["missing_sheets"],
            "unclassified_reasons": out["unclassified_reasons"]}


def dashboard(src, run_dir):
    a = json.load(open(os.path.join(run_dir, "01_analyst.json"), encoding="utf-8"))
    out = run("dashboard", DASH, "--result", a["result_file"], "--source", src, "--out", run_dir)
    d = {"as_of": out["base_date"], **counts(out["counts"]),
         "files": {"internal": os.path.abspath(out["dashboard"]), "share": os.path.abspath(out["share"])}}
    if d["as_of"] != a["as_of"] or any(d[k] != a[k] for k in KEYS):  # T3, T4
        stop("dashboard", f"화면 숫자·기준일이 01과 다름: {d} vs {a}")
    dump(os.path.join(run_dir, "02_dashboard.json"), d)
    return {**d, "source_used": out["source_used"], "warnings": out["warnings"]}


if __name__ == "__main__":
    if len(sys.argv) != 4 or sys.argv[1] not in ("analyst", "dashboard"):
        sys.exit(__doc__)
    res = (analyst if sys.argv[1] == "analyst" else dashboard)(sys.argv[2], sys.argv[3])
    assert sum(res[k] for k in KEYS[1:]) == res["total"]  # T2
    print(json.dumps(res, ensure_ascii=False))
