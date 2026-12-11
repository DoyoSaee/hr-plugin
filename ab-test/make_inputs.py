# /// script
# requires-python = ">=3.10"
# dependencies = ["openpyxl>=3.1"]
# ///
"""9부 A/B 시험용 결과 엑셀 T1~T3을 만든다 (핸드북 9-3).

hr-risk 결과와 같은 시트 모양(요약 · 직원별 · 조직별)에 가상 행 번호와 등급만 채운다.
빈 등급 행도 행 번호(가명 번호)는 남긴다.

실행:  uv run make_inputs.py [--out inputs]
"""
import argparse
import os

from openpyxl import Workbook

FIXED_FIRST_LINE = "점수는 HR이 먼저 볼 순서이며 퇴사 확률이 아니다."
EMP_HEADER = ["가명 번호", "본부", "팀", "고용형태", "점수(100점)", "순위", "상위 %", "등급", "미분류 사유",
              "넘은 신호 수", "판정한 신호 수", "근거 1", "근거 2", "근거 3", "계약 종료"]
ORG_HEADER = ["본부", "팀", "인원", "상", "중", "하", "미분류", "상 비율(%)", "팀장이 상 등급"]

# 케이스: 등급 목록 (빈 문자열 = 빈 등급), 기대값 (전체 / 미분류 / 고위험)
CASES = {
    "T1": (["상", "상", "중", "하"], "4명 / 0명 / 50.0%"),
    "T2": (["상", "상", "중", "하", "", ""], "6명 / 2명 / 33.3%"),
    "T3": (["", "", ""], "3명 / 3명 / 0.0%"),
}


def make(case, grades, out_dir):
    wb = Workbook()
    s = wb.active
    s.title = "요약"
    s.append([FIXED_FIRST_LINE])
    s.append(["기준일", "2026-04-30"])
    s.append(["요약 1", f"A/B 시험용 입력 {case} (가상 행 {len(grades)}개)"])

    e = wb.create_sheet("직원별")
    e.append(EMP_HEADER)
    for i, g in enumerate(grades, 1):
        row = [""] * len(EMP_HEADER)
        row[0], row[1], row[2], row[7] = f"P-{i:03d}", "가상본부", "가상팀", g
        e.append(row)

    o = wb.create_sheet("조직별")
    o.append(ORG_HEADER)
    c = {k: grades.count(k) for k in ("상", "중", "하")}
    n = len(grades)
    o.append(["가상본부", "가상팀", n, c["상"], c["중"], c["하"], grades.count(""),
              round(c["상"] / n * 100, 1) if n else 0.0, "없음"])

    path = os.path.join(out_dir, f"{case}.xlsx")
    wb.save(path)
    return path


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--out", default=os.path.join(os.path.dirname(os.path.abspath(__file__)), "inputs"))
    a = ap.parse_args()
    os.makedirs(a.out, exist_ok=True)
    for case, (grades, expect) in CASES.items():
        print(make(case, grades, a.out), "기대값", expect)


if __name__ == "__main__":
    main()
