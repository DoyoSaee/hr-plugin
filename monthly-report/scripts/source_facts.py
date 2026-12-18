# /// script
# dependencies = ["openpyxl>=3.1"]
# ///
"""원본 인사 엑셀의 기준일과 직원 수를 한 줄 JSON으로 출력한다. 퇴사라벨 시트는 열지 않는다.
사용: uv run -q <이 파일> <원본.xlsx>"""
import json, sys
from openpyxl import load_workbook

wb = load_workbook(sys.argv[1], read_only=True, data_only=True)
as_of = next(str(r[1])[:10] for r in wb["개요"].iter_rows(values_only=True) if r and r[0] == "기준일")
total = sum(1 for r in wb["v_employees_current"].iter_rows(min_row=2, values_only=True) if r and r[0] is not None)
print(json.dumps({"as_of": as_of, "total": total}, ensure_ascii=False))
