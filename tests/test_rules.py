"""업무 규칙(R1~R5) 단위 테스트 — Excel 없이 실행된다.

실행: py -m pytest -q
"""
import datetime as dt
import sys
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import SCM_Cargo_Tracking as m  # noqa: E402

ETD = dt.datetime(2026, 12, 1)
ETA = dt.datetime(2026, 12, 8)


def fwd(row, bl, status=None, etd=ETD, eta=ETA, vsl="VESSEL A", qty=2):
    """포워더 행(A:Q) 만들기. A=관리대상, I=B/L, J=ETD, K=ETA, O=VSL, Q=수량"""
    v = [None] * 17
    v[0] = status
    v[4] = "PO-001"      # E  -> SCM D (PO#)
    v[8] = bl            # I  -> SCM H (B/L)
    v[9] = etd           # J  -> SCM I (E-T-D)
    v[10] = eta          # K  -> SCM J (E-T-A)
    v[14] = vsl          # O  -> SCM N (VSL)
    v[16] = qty          # Q  -> SCM P (CNTRQ'TY)
    return m.ForwarderRow(row, v)


def scm(bl, etd=ETD, eta=ETA, vsl="VESSEL A", qty=2):
    """SCM '신고 계획' 행(B:T, 19칸). 포워더 행과 같은 값으로 시작한다."""
    v = [None] * 19
    v[4 - 2] = "PO-001"
    v[8 - 2] = bl
    v[9 - 2] = etd
    v[10 - 2] = eta
    v[14 - 2] = vsl
    v[16 - 2] = qty
    return v


# ---------- 값 비교 ----------

def test_same_value_in_different_forms():
    assert m.values_equal(100, "100 ")
    assert m.values_equal(None, "-")              # 빈칸·'-'는 같은 빈값
    assert m.values_equal(dt.date(2026, 11, 26), 46352)  # 날짜와 Excel 일련번호
    assert not m.values_equal("abc", "ABC")       # 문자는 대소문자 구분


def test_bl_key_ignores_number_vs_text():
    assert m.bl_key(5461057206.0) == m.bl_key("5461057206") == "5461057206"


# ---------- R1 관리 대상 판정 ----------

def test_r1_classify():
    assert m.classify(fwd(2, "BL1", status="완료")) == "done"
    assert m.classify(fwd(2, "BL1", eta=None)) == "no_schedule"
    assert m.classify(fwd(2, "BL1")) == "managed"


# ---------- R2 기존 B/L 변경 ----------

def test_r2_only_changed_cells_are_updated():
    new_eta = dt.datetime(2026, 12, 10)
    plan = m.make_plan([fwd(2, "BL1", eta=new_eta)], [scm("BL1")])
    assert [(c.row, c.col, c.new) for c in plan.changes] == [(2, 10, new_eta)]
    assert plan.new_rows == []


def test_r2_blank_forwarder_value_keeps_scm_value():
    plan = m.make_plan([fwd(2, "BL1", vsl="-")], [scm("BL1")])
    assert plan.changes == []
    assert len(plan.blank_warnings) == 1


def test_unchanged_row_is_counted():
    plan = m.make_plan([fwd(2, "BL1")], [scm("BL1")])
    assert not plan.has_writes and plan.unchanged_count == 1


# ---------- R3 신규 B/L ----------

def test_r3_new_bl_is_added():
    plan = m.make_plan([fwd(2, "BL-NEW")], [scm("BL1")])
    assert [r.key for r in plan.new_rows] == ["BL-NEW"]


# ---------- R4 완료인데 SCM에 없음 ----------

def test_r4_done_but_missing_is_not_added():
    plan = m.make_plan([fwd(2, "BL-X", status="완료")], [scm("BL1")])
    assert plan.new_rows == [] and len(plan.done_missing) == 1


# ---------- R2 (SCM에 같은 B/L이 여러 행) ----------

def test_r2_all_duplicate_scm_rows_are_updated():
    plan = m.make_plan([fwd(2, "BL1", qty=3)], [scm("BL1"), scm("BL1")])
    assert sorted(c.row for c in plan.changes) == [2, 3]
    assert plan.scm_duplicates == {"BL1": [2, 3]}


# ---------- R5 포워더 파일 안 중복 B/L ----------

def test_r5_duplicate_bl_in_forwarder_stops_processing():
    with pytest.raises(m.DataRuleError):
        m.make_plan([fwd(2, "BL1"), fwd(3, "BL1")], [scm("BL1")])
