"""영구 저장소(깃허브) + 연간 시트 월별 보관 검증 (2026-11).

실행:  python tests/test_store.py

여기서 보는 것
  1) 연간 월별 값 저장·조회·덮어쓰기
  2) 빈 DB 를 만들면 `db/annual_seed.json` 에서 8·9월이 되살아나는지
  3) 연간 시트 복원 — 지난 달은 채우고, 이번 달은 건드리지 않는지
  4) 빈 달 경고 — 같은 사고(8·9월이 조용히 비는 것)가 다시 나면 잡히는지
  5) 깃허브 저장소 — 설정이 없을 때 조용히 꺼지는지(내 PC 사용에 지장 없음)
  6) 저장하면 '올릴 것 있음' 표시가 켜지는지
"""
import os
import sys
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
ROOT = Path(__file__).resolve().parents[1]

# 실제 업무 DB 를 절대 건드리지 않습니다. core.config import 전에 정해야 합니다.
_TMP = Path(tempfile.mkdtemp(prefix="fundplan_store_"))
os.environ["FUNDPLAN_DB"] = str(_TMP / "tags.db")
for _k in ("FUNDPLAN_GH_TOKEN", "FUNDPLAN_GH_REPO",
           "FUNDPLAN_GH_BRANCH", "FUNDPLAN_GH_PATH"):
    os.environ.pop(_k, None)

n_ok = 0


def ok(msg):
    global n_ok
    n_ok += 1
    print("✓", msg)


from core import gitstore                                          # noqa: E402
from core.data_store import (annual_saved_months, init_db,         # noqa: E402
                             load_annual_year, save_annual_month)

init_db()

# ── 1. 저장·조회·덮어쓰기 ─────────────────────────────────────────
save_annual_month(2099, 3, {"income.sales": 1.5, "expense.salary": 7.0},
                  {"income.sales": 0.25}, kind="actual")
h = load_annual_year(2099)
assert h[3]["krw"]["income.sales"] == 1.5
assert h[3]["usd"]["income.sales"] == 0.25
assert h[3]["kind"] == "actual"
ok("연간 월별 값 저장·조회")

save_annual_month(2099, 3, {"income.sales": 9.0}, {}, kind="plan")
h = load_annual_year(2099)
assert h[3]["krw"]["income.sales"] == 9.0, "같은 달은 덮어써야 합니다"
assert h[3]["kind"] == "plan"
ok("같은 달 다시 저장하면 덮어쓰기 (중복 행 안 생김)")

assert annual_saved_months(2099) == [3]
ok("보관된 달 목록")

# ── 2. 씨앗 복구 — 8·9월이 되살아나는지 ──────────────────────────
saved = annual_saved_months(2026)
assert 8 in saved and 9 in saved, f"8·9월이 씨앗에서 안 들어옴: {saved}"
y26 = load_annual_year(2026)
assert y26[8]["krw"]["expense.salary"] > 0, "8월 급여가 0입니다"
assert y26[9]["krw"]["income.sales"] > 0, "9월 매출이 0입니다"
ok(f"빈 DB 에서 씨앗 복구 — {len(saved)}개 달 (8·9월 포함)")

_before = len(load_annual_year(2026)[8]["krw"])
init_db()                                    # 두 번 불러도 덮어쓰지 않아야 합니다
assert len(load_annual_year(2026)[8]["krw"]) == _before
ok("재초기화해도 씨앗이 기존 값을 덮지 않음")

# ── 3·4. 연간 시트 복원 + 빈 달 경고 ─────────────────────────────
import openpyxl                                                    # noqa: E402
from openpyxl.utils import column_index_from_string as CI          # noqa: E402

from core.excel_writer import (ANNUAL_LEAF_ROW, ANNUAL_SHEET_COL,  # noqa: E402
                               SRC_ANNUAL, _restore_annual_history,
                               _warn_empty_annual_months, annual_values)

wb = openpyxl.Workbook()
ws = wb.create_sheet(SRC_ANNUAL)
rows = list(ANNUAL_LEAF_ROW.values())


def filled(month):
    c = CI(ANNUAL_SHEET_COL[month])
    return sum(1 for r in rows if ws.cell(row=r, column=c).value is not None)


hist = {4: {"krw": {k: 1.0 for k in ANNUAL_LEAF_ROW},
            "usd": {k: 0.0 for k in ANNUAL_LEAF_ROW}, "kind": "actual"},
        5: {"krw": {k: 2.0 for k in ANNUAL_LEAF_ROW},
            "usd": {k: 0.0 for k in ANNUAL_LEAF_ROW}, "kind": "actual"}}
warns = []
_restore_annual_history(wb, hist, warns, skip={5})
assert filled(4) == len(rows), "복원 대상 달이 안 채워졌습니다"
assert filled(5) == 0, "이번에 채울 달(skip)은 건드리면 안 됩니다"
ok("지난 달 복원 — 대상 달만 채우고 이번 달은 그대로 둠")

warns = []
_warn_empty_annual_months(wb, 6, 7, warns)
assert warns and "비어 있습니다" in warns[0], "빈 달 경고가 안 나왔습니다"
assert "5월" in warns[0], f"빈 달 목록이 틀립니다: {warns[0]}"
assert "4월" not in warns[0], "채워진 달까지 경고에 들어갔습니다"
ok("빈 달 경고 — 비어 있는 달만 집어냄")

full = {m: {"krw": {k: 1.0 for k in ANNUAL_LEAF_ROW},
            "usd": {k: 0.0 for k in ANNUAL_LEAF_ROW}, "kind": "actual"}
        for m in range(1, 6)}
_restore_annual_history(wb, full, [], skip=set())
warns = []
_warn_empty_annual_months(wb, 5, 5, warns)
assert not warns, f"다 채웠는데 경고가 났습니다: {warns}"
ok("빈 달이 없으면 경고 없음")


# ── 4-b. 합계·평균 열의 빠진 수식 보정 ───────────────────────────
from core.excel_writer import _fix_annual_total_formulas            # noqa: E402

wb2 = openpyxl.Workbook()
ws2 = wb2.create_sheet(SRC_ANNUAL)
ws2.cell(row=4, column=CI("AQ")).value = "합계"
ws2.cell(row=4, column=CI("AT")).value = "평균"
# 원본 워크북에 **이미 수식이 들어 있는** 행들 (마케팅비·지급이자·자산매입·투자금·
# 운용자금·FX·조달) — 이 칸은 건드리면 안 됩니다.
_HAVE = (19, 25, 26, 27, 34, 35, 37, 38, 40, 41)
for _r in _HAVE:
    ws2.cell(row=_r, column=CI("AQ")).value = f"=SUM(G{_r},J{_r})"
warns = []
_fix_annual_total_formulas(wb2, warns)
f9 = ws2.cell(row=9, column=CI("AQ")).value
assert f9 and f9.startswith("=SUM(G9,J9,"), f"합계 수식이 안 들어갔습니다: {f9}"
assert f9.endswith("AN9)"), f"12월까지 더해야 합니다: {f9}"
for _r in _HAVE:
    assert ws2.cell(row=_r, column=CI("AQ")).value == f"=SUM(G{_r},J{_r})", \
        f"원래 있던 수식을 덮어썼습니다 ({_r}행)"
assert warns and "16칸" in warns[0], warns
ok("연간 합계열 — 비어 있던 16칸만 채우고 기존 수식은 그대로")

wb3 = openpyxl.Workbook()
wb3.create_sheet(SRC_ANNUAL)                 # '합계' 머리글이 없는 경우
warns = []
_fix_annual_total_formulas(wb3, warns)
assert warns and "못 찾아" in warns[0]
ok("합계 열을 못 찾으면 건너뛰고 알려줌")


class _R:
    krw = {"income.sales": 3.0, "expense.salary": 4.0}
    usd = {"income.sales": 0.5}


k, u = annual_values(_R())
assert k["income.sales"] == 3.0 and u["income.sales"] == 0.5
assert set(k) == set(ANNUAL_LEAF_ROW), "모든 항목이 나와야 합니다(없으면 0)"
assert k["expense.capex"] == 0.0
ok("연간 한 달치 값 뽑기 — 빠진 항목은 0")

# ── 5. 깃허브 저장소: 설정이 없으면 조용히 꺼짐 ──────────────────
assert gitstore.enabled() is False
assert gitstore.pull()["ok"] is None
assert gitstore.push()["ok"] is None
gitstore.mark_dirty("테스트")          # 아무 일도 없어야 합니다
ok("저장소 설정이 없으면 아무 것도 안 함 (내 PC 사용에 지장 없음)")

cfg = gitstore.config()
assert cfg["branch"] == "data" and cfg["path"].endswith(".db")
assert "/" in cfg["repo"]
ok(f"기본 설정 — 브랜치 `{cfg['branch']}`, 경로 `{cfg['path']}`")

stt = gitstore.status()
assert stt["enabled"] is False and "repo" in stt
ok("상태 조회 (시작 화면 표시용)")

# ── 6. 저장하면 '올릴 것 있음' 이 켜지는지 ───────────────────────
os.environ["FUNDPLAN_GH_TOKEN"] = "test-token-not-used"
try:
    assert gitstore.enabled() is True
    save_annual_month(2099, 7, {"income.sales": 1.0}, {})
    assert gitstore.status()["dirty"] is True, "저장했는데 표시가 안 켜졌습니다"
    ok("저장하면 '저장소에 올릴 것 있음' 표시가 켜짐")
finally:
    os.environ.pop("FUNDPLAN_GH_TOKEN", None)
    gitstore.flush  # noqa: B018  (타이머는 데몬이라 그냥 둬도 됩니다)

seed = ROOT / "db" / "annual_seed.json"
assert seed.exists() and seed.stat().st_size > 1000
ok("복구용 씨앗 파일이 리포에 들어 있음")


# ── 7. 서식기준 파일 — .xlsm 과 .xlsx 둘 다 받는지 ───────────────
from core.excel_writer import style_ref_path                       # noqa: E402

_tpl = style_ref_path().parent
_xlsm = _tpl / "서식기준.xlsm"
_xlsx = _tpl / "서식기준.xlsx"
# 실제 쓰시는 파일이 있을 수 있으니 잠시 치워 두고, 끝나면 되돌립니다.
_baks = {}
for _p in (_xlsm, _xlsx):
    if _p.exists():
        _b = _p.with_suffix(_p.suffix + ".bak")
        _p.rename(_b)
        _baks[_p] = _b
try:
    assert style_ref_path().name == "서식기준.xlsm", "없을 땐 .xlsm 이름으로 안내해야 합니다"
    _xlsx.write_bytes(b"x")
    assert style_ref_path().name == "서식기준.xlsx", \
        f".xlsx 를 못 찾았습니다: {style_ref_path().name}"
    ok(".xlsx 로 저장한 서식기준 파일도 찾음 (예전에는 조용히 무시됐습니다)")
    _xlsm.write_bytes(b"x")
    assert style_ref_path().name == "서식기준.xlsm", "둘 다 있으면 .xlsm 이 먼저"
    ok("둘 다 있으면 .xlsm 우선")
finally:
    for _p in (_xlsx, _xlsm):
        if _p.exists() and _p.stat().st_size == 1:
            _p.unlink()
    for _p, _b in _baks.items():
        if _b.exists():
            _b.rename(_p)

# ── 8. 빈 달 보호 — 자료 없이 산출해도 기록을 덮지 않는지 (정적 검사) ──
_src = (ROOT / "core" / "outputs.py").read_text(encoding="utf-8")
_i = _src.index("save_annual_month(year, actual_month")
_head = _src[:_i]
assert _head.rstrip().endswith("a_krw, a_usd = annual_values(res)"), "가드 구조가 바뀌었습니다"
assert "if actual:" in _head[-300:], \
    "거래가 없을 때 연간 기록을 덮지 않도록 막는 `if actual:` 가 없습니다"
assert "if plan:" in _src[_i:_i + 400], "계획월에도 같은 가드가 필요합니다"
ok("자료 없이 산출해도 그 달 연간 기록을 덮지 않음 (0 으로 지워지는 사고 방지)")


# ── 9. 화면에 찍는 시각이 한국 시간인지 ─────────────────────────
import datetime as _dt                                            # noqa: E402
from core.period import KST, now_kst                              # noqa: E402

_v = now_kst()
assert len(_v) == 16 and _v[4] == "-" and _v[13] == ":", f"형식이 다릅니다: {_v}"
_gap = abs((_dt.datetime.strptime(_v, "%Y-%m-%d %H:%M")
            - _dt.datetime.now(KST).replace(tzinfo=None)).total_seconds())
assert _gap < 120, f"한국 시간과 {_gap:.0f}초 차이납니다"
ok("화면 시각이 한국 시간 (서버가 UTC 여도 9시간 어긋나지 않음)")

for _f in ("core/gitstore.py", "core/outputs.py"):
    _t = (ROOT / _f).read_text(encoding="utf-8")
    assert 'strftime("%Y-%m-%d %H:%M")' not in _t, \
        f"{_f} 에 서버 시간 그대로 쓰는 곳이 남아 있습니다"
ok("저장·산출 시각 표시가 모두 한국 시간으로 통일됨")



# ── 10. 연말(12월 실적 + 1월 계획) — 1월 실적을 덮지 않는지 ──────
import inspect                                                     # noqa: E402

from core import excel_writer as _ew                                # noqa: E402

_bw = inspect.getsource(_ew.build_workbook)
assert "plan_next_year = plan_month < actual_month" in _bw, \
    "연말 판정(계획월이 다음 해인지)이 없습니다"
assert "_plan_for_year = None if plan_next_year else plan_result" in _bw, \
    "연말에 자금실적 시트의 계획월 기입을 막는 처리가 없습니다"
assert "if plan_txns and not plan_next_year:" in _bw, \
    "연말에는 올해 1월을 복원 대상에서 빼면 안 됩니다"
assert "if actual_txns:" in _bw and "_skip.add(actual_month)" in _bw, \
    "거래가 없는 달은 복원 대상으로 넘겨야 합니다"
assert "values=bool(actual_txns)" in _bw, \
    "거래가 없으면 연간 시트에 0 을 쓰지 않아야 합니다"
assert "if plan_next_year:" in _bw and "_fill_annual_sheet(wb, plan_result, plan_month" in _bw
ok("연말 12월 작업 — 다음 해 1월 계획이 올해 1월 실적을 덮지 않음")

# 연간 시트에서 실제로 1월이 보존되는지 (복원 + 계획월 기입 금지)
wb4 = openpyxl.Workbook()
ws4 = wb4.create_sheet(SRC_ANNUAL)
_hist = {m: {"krw": {k: float(m) for k in ANNUAL_LEAF_ROW},
             "usd": {k: 0.0 for k in ANNUAL_LEAF_ROW}, "kind": "actual"}
         for m in range(1, 13)}
_restore_annual_history(wb4, _hist, [], skip={12})      # 연말: 12월만 제외
_c1 = CI(ANNUAL_SHEET_COL[1])
assert ws4.cell(row=9, column=_c1).value == 1.0, \
    f"1월 실적이 복원되지 않았습니다: {ws4.cell(row=9, column=_c1).value}"
ok("연말에도 1월 실적이 그대로 복원됨")

# ── 11. 빈 칸(NaN) 저장 사고 — 2026-12 ──────────────────────────
# 증상: 3번 화면 표에서 새 줄을 추가하고 금액을 비우면 3·4번 화면이
#       TypeError 로 통째로 안 열렸다. 부서는 "nan" 으로 찍혔다.
# 원인: 판다스 NaN 은 파이썬에서 **참** → `값 or 0` 통과 → SQLite 가 NULL 저장.
import sqlite3 as _sq                                              # noqa: E402

from core.config import DB_PATH as _DB                             # noqa: E402
from core.data_store import (Txn, clean_num, dept_counts,          # noqa: E402
                             load_transactions, save_transactions)

_nan = float("nan")
assert (_nan or 0) != (_nan or 0), "전제 확인: NaN 은 참이라 `or 0` 을 통과한다"
for _v, _want in ((None, 0.0), (_nan, 0.0), ("", 0.0), ("nan", 0.0),
                  ("1,234", 1234.0), (5, 5.0), ("3.5", 3.5), ("abc", 0.0)):
    assert clean_num(_v) == _want, f"clean_num({_v!r}) → {clean_num(_v)}"
ok("빈 칸·NaN·글자 금액을 0 으로 정리 (clean_num)")

# 예전 버전이 저장해 둔 '망가진 줄' 을 그대로 재현
_c = _sq.connect(_DB)
_c.execute(
    "INSERT INTO transactions (period,kind,dept,txn_date,counterpart,memo,tag,"
    "currency,amount_in,amount_out,source,excluded) VALUES (?,?,?,?,?,?,?,?,?,?,?,?)",
    ("2099-11", "plan", str(_nan), "", "테스트", "신규 지출", "기타지출",
     "KRW", _nan, _nan, "manual", 0))
_c.commit()
assert _c.execute("SELECT amount_in FROM transactions WHERE period='2099-11'"
                  ).fetchone()[0] is None, "전제 확인: SQLite 는 NaN 을 NULL 로 담는다"
_c.close()

_t = load_transactions("2099-11", "plan")[0]
assert _t.amount == 0.0 and _t.direction == "out", "예전엔 여기서 TypeError 였습니다"
assert _t.dept == "", f'부서에 "nan" 이 남았습니다: {_t.dept!r}'
assert round(_t.amount, 2) == 0.0
ok("NULL 금액·\"nan\" 부서가 든 줄을 읽어도 화면이 안 깨짐")

init_db()                                    # 수리 한 번
_c = _sq.connect(_DB)
_row = _c.execute("SELECT dept, amount_in, amount_out FROM transactions "
                  "WHERE period='2099-11'").fetchone()
_c.close()
assert _row == ("", 0.0, 0.0), f"DB 수리가 안 됐습니다: {_row}"
ok("이미 저장된 망가진 줄을 시작할 때 한 번 바로잡음 (_repair_txns)")

assert "nan" not in dept_counts("2099-11", "plan")
ok('부서 집계에 "nan" 이 안 나옴')

save_transactions([Txn(period="2099-12", kind="plan", dept=_nan, memo=_nan,
                       counterpart="거래처", tag="기타지출",
                       amount_in=_nan, amount_out=_nan)])
_n = load_transactions("2099-12", "plan")[0]
assert _n.amount_in == 0.0 and _n.amount_out == 0.0 and _n.dept == "" and _n.memo == ""
ok("새로 저장할 때도 NaN 이 DB 에 안 들어감")

_src = (ROOT / "app" / "pages" / "3_Manage_Data.py").read_text(encoding="utf-8")
assert "float(r.get(" not in _src and "str(r.get(" not in _src, \
    "3번 화면에 NaN 을 그대로 통과시키는 `float(... or 0)` 이 남아 있습니다"
assert "clean_num(r.get(\"입금\"))" in _src and "clean_text(r.get(\"부서\"))" in _src
ok("3번 화면 저장 경로가 clean_num/clean_text 를 씀 (정적 검사)")

assert "n_skip" in _src and "유령 거래" in _src
ok("완전히 빈 줄은 저장하지 않고 건너뜀")


print(f"\n총 {n_ok}개 항목 통과")
