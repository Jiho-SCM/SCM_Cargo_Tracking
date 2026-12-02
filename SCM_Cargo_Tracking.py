# -*- coding: utf-8 -*-
"""SCM Cargo Tracking Automation v2 (신고 계획 자동 업데이트)

포워더 Cargo Tracking 파일(A·B·C사 공통 양식, 'Tracking' 시트)을 감시하다가
새 파일이 들어오면 포워더 E:Q를 SCM 통합문서 '신고 계획' 시트 D:P에 B/L-NO 기준으로 반영한다.
파일명: (A사) Cargo Tracking 20261201 / (B사) … / (C사) …

[업무 규칙]
R1 관리 대상: 포워더 A열(관리대상)이 '완료'가 아니고, E-T-D(J)와 E-T-A(K)가 둘 다 날짜인 행
R2 기존 B/L: SCM D:P에서 값이 다른 셀만 포워더 값으로 바꾸고 빨간 글씨 (H열은 쓰지 않음)
   - 포워더 칸이 비어 있거나 '-'이면 SCM 값을 지우지 않고 [확인 필요] 기록
   - SCM에 같은 B/L이 여러 행이면 모든 행을 같은 방식으로 갱신
R3 신규 B/L: 관리 대상인데 SCM에 없으면 마지막 데이터 아래에 포워더 E:Q → SCM D:P 복사, 빨간 글씨
   - B·R·S 수식과 B:T 서식은 마지막 데이터 행에서 이어받고, C·Q·T 값은 비움
R4 '완료'인데 SCM에 없는 B/L: 등록하지 않고 [확인 필요] 기록
R5 포워더 파일 안에 같은 B/L이 여러 행이면 처리 중단

[실행]
    py SCM_Cargo_Tracking.py                    TEST_MODE=True : 같은 폴더의 테스트 SCM에 바로 반영
                                                 TEST_MODE=False: 폴더 감시(운영)
    py SCM_Cargo_Tracking.py --once 파일경로    파일 1개만 처리하고 종료
    py SCM_Cargo_Tracking.py --once 파일경로 --dry-run
                                                 변경 예정 내역만 기록, SCM 저장 안 함
    py SCM_Cargo_Tracking.py --scm-dir 테스트SCM폴더 --tracking-dir 테스트감시폴더
                                                 실제 SCM을 건드리지 않는 테스트 운영
    py SCM_Cargo_Tracking.py --scm-file "신고 계획 자동화.xlsm" --once 포워더파일 --dry-run
                                                 SCM 파일을 직접 지정(이름 규칙 무시)
"""
from __future__ import annotations

import argparse
import datetime as dt
import json
import logging
import logging.handlers
import os
import queue
import re
import shutil
import subprocess
import sys
import threading
import time
import traceback
import zipfile
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Callable

# ============================================================
# 0. 실행 모드
# ============================================================
TEST_MODE = False
TEST_SCM_FILE_NAME = '신고 계획 자동화.xlsm'

# ============================================================
# 1. 사용자 환경 설정
# ============================================================
DESKTOP = Path.home() / "Desktop"
SCM_DIR = DESKTOP / "컨테이너 이송"
TRACKING_DIR = DESKTOP / "Cargo Tracking"
BACKUP_DIR = SCM_DIR / '자동화_백업'
LOG_DIR = TRACKING_DIR / '자동화_로그'
STATE_FILE = LOG_DIR / '처리기록_cargo_tracking.json'
LOG_FILE_NAME = "SCM_Cargo_Tracking.log"

SCM_PREFIX = 'SCM_수입상품_일정'   # SCM 파일명 접두어(사내 규칙에 맞게 변경)
SCM_EXTENSIONS = (".xlsm",)
SCM_LOCK_FILE = SCM_DIR / "scm_write.lock"
BACKUP_KEEP = 30
SCM_FILE_OVERRIDE: Path | None = None

TARGET_SHEET = '신고 계획'
SCM_FIRST_DATA_ROW = 2
SCM_EXPECTED_HEADERS = {
    2: "Vendor", 3: '구분', 4: "PO#", 5: "Cut off", 6: "Logis", 7: "Invoice-No",
    8: "B/L-NO", 9: "E-T-D", 10: "E-T-A", 11: "FT", 12: '선적항', 13: '하역항',
    14: "VSL", 15: "TMN", 16: "CNTRQ'TY", 17: '수입신고일', 18: '첫배차',
    19: '마지막배차', 20: '수출입시스템',
}
SCM_FIRST_COL, SCM_LAST_COL = 2, 20
DATA_FIRST_COL, DATA_LAST_COL = 4, 16
KEY_COL = 8                                    # H (B/L-NO)
SCM_FORMULA_COLS = (2, 18, 19)
SCM_CLEAR_COLS_ON_NEW_ROW = (3, 17, 20)
DATE_FORMAT_BY_COL = {5: "mm-dd-yy", 9: "mm/dd(aaa)", 10: "mm/dd(aaa)"}
DEFAULT_DATE_FORMAT = "yyyy-mm-dd"

FWD_FIRST_DATA_ROW = 2
FWD_EXPECTED_HEADERS = {
    1: '관리대상',
    5: "PO No.", 6: "CUT-OFF", 7: "Logistics", 8: "Invoice-No.", 9: "B/L-No.",
    10: "E-T-D", 11: "E-T-A", 12: "FT", 13: "POL", 14: "POD", 15: "VSL",
    16: '터미널', 17: "Q'TY",
}
FWD_STATUS_COL = 1
FWD_KEY_COL = 9          # I B/L-No.
FWD_ETD_COL = 10         # J
FWD_ETA_COL = 11         # K
FWD_COL_OFFSET = 1
FWD_LAST_READ_COL = 17
_FORWARDER_NAME_RE = re.compile(r"\(([^()]+)\)")
FORWARDER_SHEET = "Tracking"
DONE_TEXT = '완료'
BLANK_TOKENS = ("", "-")

SCAN_INTERVAL_SEC = 30
FILE_STABLE_SECONDS = 3.0
FILE_WAIT_TIMEOUT_SEC = 180
MAX_ATTEMPTS = 3
RETRY_DELAY_SEC = 300
BUSY_RETRY_SEC = 60
LOCK_WAIT_SEC = 120
JOB_TIMEOUT_SEC = 900

# Excel COM
COM_RETRY_MAX = 8
COM_RETRY_HRESULTS = {-2147418111, -2147417846}
XL_UP = -4162
XL_CALC_MANUAL = -4135
XL_CALC_AUTOMATIC = -4105
MSO_AUTOMATION_SECURITY_FORCE_DISABLE = 3
RED = 255
MAX_ADDRESS_LEN = 240

FORWARDER_EXTENSIONS = (".xlsx", ".xlsm")
FORWARDER_NAME_KEYWORD = "Cargo Tracking"

log = logging.getLogger("scm_cargo")


# ============================================================
# 2. 예외 종류 (재시도 여부 판단용)
# ============================================================
class ScmBusyError(Exception):
    'SCM이 열려 있거나 다른 프로그램이 쓰는 중. 실패로 세지 않고 잠시 후 다시 시도.'


class InvalidForwarderFile(Exception):
    '포워더 양식이 아님 또는 파일 내용 오류. 같은 파일은 다시 시도하지 않음.'


class DataRuleError(Exception):
    '업무 규칙상 자동 처리를 멈춰야 하는 데이터(중복 등).'


# ============================================================
# 3. 값 정규화·비교 (Excel 없이 동작, 단위 테스트 대상)
# ============================================================
_WS_RE = re.compile(r"\s+")
_NUMERIC_RE = re.compile(r"^[+-]?(\d{1,3}(,\d{3})+|\d+)?(\.\d+)?([eE][+-]?\d+)?$")
_EXCEL_COERCE_RE = re.compile(
    r"^\s*("
    r"[+-]?[\d,]*\.?\d+([eE][+-]?\d+)?%?"
    r"|[\d][\d\s,.]*"
    r"|\d{1,4}[/\-.]\d{1,2}([/\-.]\d{1,4})?"       # 12/5, 2026-12-05, 12.5
    r"|\d{1,2}:\d{2}(:\d{2})?"
    r"|TRUE|FALSE"
    r")\s*$",
    re.IGNORECASE,
)
_EXCEL_EPOCH = dt.date(1899, 12, 30)


def clean_text(value: str) -> str:
    return _WS_RE.sub(" ", value.replace("\xa0", " ")).strip()


def is_date_value(value: Any) -> bool:
    return isinstance(value, (dt.datetime, dt.date))


def to_date(value: Any) -> dt.date:
    return dt.date(value.year, value.month, value.day)


def is_blank(value: Any) -> bool:
    if value is None:
        return True
    if isinstance(value, str):
        return clean_text(value) in BLANK_TOKENS
    return False


def bl_key(value: Any) -> str:
    "B/L 식별키. 숫자형 B/L(5461057206.0)과 문자 B/L('5461057206')을 같게 본다."
    if value is None:
        return ""
    if isinstance(value, bool):
        return str(value).upper()
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    if isinstance(value, (int, float)):
        return str(value)
    return clean_text(str(value)).upper()


def _comparable(value: Any) -> tuple:
    if is_blank(value):
        return ("blank",)
    if is_date_value(value):
        return ("date", to_date(value))
    if isinstance(value, bool):
        return ("text", str(value).upper())
    if isinstance(value, (int, float)):
        return ("num", round(float(value), 9))
    text = clean_text(str(value))
    if _NUMERIC_RE.match(text):
        try:
            return ("num", round(float(text.replace(",", "")), 9))
        except ValueError:
            pass
    return ("text", text)


def values_equal(a: Any, b: Any) -> bool:
    '\n    업무상 같은 값인지 판단.\n    - None, 공백, \'-\'는 모두 빈칸\n    - 100 == 100.0 == "100" == "100 "\n    - 날짜는 날짜 부분만 비교, 날짜와 Excel 날짜 일련번호(46350)도 같은 날로 봄\n    - 문자는 앞뒤 공백·줄바꿈·연속 공백·NBSP 차이를 무시(대소문자는 구분)\n    '
    ca, cb = _comparable(a), _comparable(b)
    if ca == cb:
        return True
    kinds = {ca[0], cb[0]}
    if kinds == {"date", "num"}:
        date_v = ca[1] if ca[0] == "date" else cb[1]
        num_v = cb[1] if ca[0] == "date" else ca[1]
        if float(num_v).is_integer() and 1 <= num_v <= 2958465:
            return _EXCEL_EPOCH + dt.timedelta(days=int(num_v)) == date_v
    return False


def to_excel_value(value: Any) -> Any:
    'Excel에 쓸 값. 형식을 훼손하지 않도록 변환.'
    if value is None:
        return None
    if is_date_value(value):
        return float((to_date(value) - _EXCEL_EPOCH).days)
    if isinstance(value, float) and value.is_integer() and abs(value) < 1e15:
        return int(value)
    if isinstance(value, str):
        if value and (_EXCEL_COERCE_RE.match(value) or value[0] in "=+@"):
            return "'" + value
        return value
    return value


def display(value: Any) -> str:
    if value is None:
        return '(빈칸)'
    if is_date_value(value):
        return to_date(value).isoformat()
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return repr(value) if isinstance(value, str) else str(value)


def col_letter(col: int) -> str:
    letters = ""
    while col:
        col, rem = divmod(col - 1, 26)
        letters = chr(65 + rem) + letters
    return letters


# ============================================================
# 4. 포워더 행 판정 · 변경 계획 수립 (Excel 없이 동작, 단위 테스트 대상)
# ============================================================
@dataclass
class ForwarderRow:
    row: int
    values: list[Any]

    def col(self, col: int) -> Any:
        return self.values[col - 1] if col - 1 < len(self.values) else None

    @property
    def key(self) -> str:
        return bl_key(self.col(FWD_KEY_COL))

    def scm_value(self, scm_col: int) -> Any:
        'SCM 열 번호(D~P)에 들어갈 포워더 값(포워더 E~Q)'
        return self.col(scm_col + FWD_COL_OFFSET)

    @property
    def data(self) -> list[Any]:
        'SCM D:P에 들어갈 13개 값(포워더 E:Q)'
        return [self.scm_value(c) for c in range(DATA_FIRST_COL, DATA_LAST_COL + 1)]


def classify(row: ForwarderRow) -> str:
    """R1: 'done' | 'no_schedule' | 'managed'"""
    status = row.col(FWD_STATUS_COL)
    if isinstance(status, str) and clean_text(status) == DONE_TEXT:
        return "done"
    if not (is_date_value(row.col(FWD_ETD_COL)) and is_date_value(row.col(FWD_ETA_COL))):
        return "no_schedule"
    return "managed"


@dataclass
class CellChange:
    row: int
    col: int
    old: Any
    new: Any
    bl: str


@dataclass
class Plan:
    changes: list[CellChange] = field(default_factory=list)
    new_rows: list[ForwarderRow] = field(default_factory=list)
    blank_warnings: list[str] = field(default_factory=list)
    done_missing: list[str] = field(default_factory=list)
    scm_duplicates: dict[str, list[int]] = field(default_factory=dict)
    forwarder_total: int = 0
    done_count: int = 0
    no_schedule_count: int = 0
    managed_count: int = 0
    unchanged_count: int = 0

    @property
    def changed_rows(self) -> int:
        return len({c.row for c in self.changes})

    @property
    def has_writes(self) -> bool:
        return bool(self.changes or self.new_rows)


def build_scm_index(scm_values: list[list[Any]], first_row: int) -> dict[str, list[int]]:
    'scm_values: B:T 2차원 값(첫 행 = first_row). B/L키 → 행 번호 목록'
    index: dict[str, list[int]] = {}
    key_pos = KEY_COL - SCM_FIRST_COL
    for offset, row_values in enumerate(scm_values):
        key = bl_key(row_values[key_pos])
        if key:
            index.setdefault(key, []).append(first_row + offset)
    return index


def make_plan(fwd_rows: list[ForwarderRow], scm_values: list[list[Any]],
              scm_first_row: int = SCM_FIRST_DATA_ROW) -> Plan:
    plan = Plan(forwarder_total=len(fwd_rows))

    seen: dict[str, list[int]] = {}
    for r in fwd_rows:
        seen.setdefault(r.key, []).append(r.row)
    dups = {k: v for k, v in seen.items() if len(v) > 1}
    if dups:
        detail = "; ".join(f"{k}(행 {', '.join(map(str, v))})" for k, v in list(dups.items())[:20])
        raise DataRuleError(f"포워더 파일 안에 같은 B/L-NO가 여러 행 있습니다: {detail}")

    index = build_scm_index(scm_values, scm_first_row)
    plan.scm_duplicates = {k: v for k, v in index.items() if len(v) > 1}

    for r in fwd_rows:
        kind = classify(r)
        if kind == "done":
            plan.done_count += 1
            if r.key not in index:                                   # R4
                plan.done_missing.append(f"{r.col(FWD_KEY_COL)} (포워더 {r.row}행)")
            continue
        if kind == "no_schedule":
            plan.no_schedule_count += 1
            continue
        plan.managed_count += 1

        if r.key not in index:                                       # R3
            plan.new_rows.append(r)
            continue

        row_changed = False
        for scm_row in index[r.key]:                                 # R2
            scm_row_values = scm_values[scm_row - scm_first_row]
            for col in range(DATA_FIRST_COL, DATA_LAST_COL + 1):
                if col == KEY_COL:
                    continue
                new = r.scm_value(col)
                old = scm_row_values[col - SCM_FIRST_COL]
                if values_equal(old, new):
                    continue
                if is_blank(new):
                    plan.blank_warnings.append(
                        f"{r.col(FWD_KEY_COL)} SCM {col_letter(col)}{scm_row}: "
                        f"포워더 값이 비어 있어 SCM 값 {display(old)} 유지"
                    )
                    continue
                plan.changes.append(CellChange(scm_row, col, old, new, str(r.col(FWD_KEY_COL))))
                row_changed = True
        if not row_changed:
            plan.unchanged_count += 1
    return plan


# ============================================================
# 5. 처리 시간 측정
# ============================================================
class StepTimer:
    def __init__(self) -> None:
        self.start = time.perf_counter()
        self.steps: list[tuple[str, float]] = []

    def step(self, name: str):
        timer = self

        class _Ctx:
            def __enter__(self_inner):
                self_inner.t0 = time.perf_counter()
                return self_inner

            def __exit__(self_inner, exc_type, exc, tb):
                elapsed = time.perf_counter() - self_inner.t0
                timer.steps.append((name, elapsed))
                log.info('  %-22s %7.2f초%s', name, elapsed, '  (오류로 중단)' if exc_type else "")
                return False
        return _Ctx()

    @property
    def total(self) -> float:
        return time.perf_counter() - self.start


# ============================================================
# 6. Excel COM 세션
# ============================================================
def com_call(func: Callable[[], Any], what: str) -> Any:
    'Excel이 바빠 호출을 거부하면 0.5→1→2…초(최대 5초) 간격으로 제한 횟수만큼 재시도.'
    import pywintypes
    delay = 0.5
    for attempt in range(1, COM_RETRY_MAX + 1):
        try:
            return func()
        except pywintypes.com_error as exc:
            if exc.hresult in COM_RETRY_HRESULTS and attempt < COM_RETRY_MAX:
                log.warning('Excel 응답 대기(%s) %d/%d회, %.1f초 후 재시도', what, attempt, COM_RETRY_MAX, delay)
                time.sleep(delay)
                delay = min(delay * 2, 5.0)
                continue
            raise


class ExcelSession:
    '전용 Excel 프로세스 1개. 매크로·이벤트·화면 갱신·알림을 끄고 사용한 뒤 반드시 종료.'

    def __init__(self) -> None:
        self.app = None
        self.pid: int | None = None

    def __enter__(self) -> "ExcelSession":
        import win32com.client as win32
        self.app = win32.DispatchEx("Excel.Application")
        try:
            import win32process
            self.pid = win32process.GetWindowThreadProcessId(self.app.Hwnd)[1]
        except Exception:
            self.pid = None
        app = self.app
        app.Visible = False
        app.DisplayAlerts = False
        app.ScreenUpdating = False
        app.EnableEvents = False
        app.AskToUpdateLinks = False
        try:
            app.AutomationSecurity = MSO_AUTOMATION_SECURITY_FORCE_DISABLE
        except Exception:
            log.warning('AutomationSecurity 설정 실패(계속 진행)')
        log.info('  Excel 시작 (PID %s)', self.pid)
        return self

    def open(self, path: Path, read_only: bool):
        full = str(Path(path).resolve())
        return com_call(lambda: self.app.Workbooks.Open(
            full, UpdateLinks=0, ReadOnly=read_only, IgnoreReadOnlyRecommended=True,
            AddToMru=False), f"열기 {path.name}")

    def set_calculation(self, mode: int) -> None:
        com_call(lambda: setattr(self.app, "Calculation", mode), '계산 모드')

    def kill(self) -> None:
        if self.pid:
            subprocess.run(["taskkill", "/F", "/PID", str(self.pid)],
                           capture_output=True, check=False)
            log.warning('  Excel 강제 종료 (PID %s)', self.pid)

    def __exit__(self, exc_type, exc, tb) -> bool:
        if self.app is not None:
            try:
                for wb in list(self.app.Workbooks):
                    try:
                        wb.Close(SaveChanges=False)
                    except Exception:
                        pass
                self.app.Quit()
            except Exception:
                pass
            self.app = None
        if self.pid:
            threading.Thread(target=_reap_excel, args=(self.pid,), daemon=True).start()
        return False


def _reap_excel(pid: int, wait_sec: float = 30.0) -> None:
    deadline = time.time() + wait_sec
    while time.time() < deadline:
        time.sleep(2)
        if not _pid_alive(pid):
            return
    if _pid_alive(pid):
        subprocess.run(["taskkill", "/F", "/PID", str(pid)], capture_output=True, check=False)
        log.warning('  종료되지 않은 Excel 정리 (PID %s)', pid)


def _pid_alive(pid: int) -> bool:
    if os.name != "nt":
        return False
    out = subprocess.run(["tasklist", "/FI", f"PID eq {pid}", "/NH"],
                         capture_output=True, text=True, check=False).stdout
    return str(pid) in out


def _as_2d(value: Any) -> list[list[Any]]:
    if value is None:
        return [[None]]
    if not isinstance(value, tuple):
        return [[value]]
    if value and not isinstance(value[0], tuple):
        return [list(value)]
    return [list(r) for r in value]


def _address_chunks(addresses: list[str]) -> list[str]:
    chunks, current = [], ""
    for addr in addresses:
        candidate = f"{current},{addr}" if current else addr
        if len(candidate) > MAX_ADDRESS_LEN and current:
            chunks.append(current)
            current = addr
        else:
            current = candidate
    if current:
        chunks.append(current)
    return chunks


def _row_runs(cols: list[int]) -> list[tuple[int, int]]:
    '정렬된 열 번호 → 연속 구간 [(시작, 끝)]'
    runs: list[tuple[int, int]] = []
    for c in sorted(cols):
        if runs and c == runs[-1][1] + 1:
            runs[-1] = (runs[-1][0], c)
        else:
            runs.append((c, c))
    return runs


# ============================================================
# 7. 파일 찾기 · 잠금 · 백업
# ============================================================
def locate_scm_file(scm_dir: Path = None) -> Path:
    if SCM_FILE_OVERRIDE is not None:
        if not SCM_FILE_OVERRIDE.is_file():
            raise FileNotFoundError(f"지정한 SCM 파일이 없습니다: {SCM_FILE_OVERRIDE}")
        if SCM_FILE_OVERRIDE.suffix.lower() not in SCM_EXTENSIONS:
            raise RuntimeError(f"SCM 파일은 {'/'.join(SCM_EXTENSIONS)} 형식이어야 합니다: {SCM_FILE_OVERRIDE.name}")
        return SCM_FILE_OVERRIDE
    scm_dir = scm_dir or SCM_DIR
    if not scm_dir.exists():
        raise FileNotFoundError(f"SCM 폴더를 찾을 수 없습니다: {scm_dir}")
    files = [p for p in scm_dir.iterdir()
             if p.is_file() and p.name.startswith(SCM_PREFIX) and not p.name.startswith("~$")]
    targets = [p for p in files if p.suffix.lower() in SCM_EXTENSIONS]
    ignored = [p for p in files if p.suffix.lower() not in SCM_EXTENSIONS]
    for p in ignored:
        log.info('[안내] SCM 대상이 아닌 확장자라 무시: %s', p.name)
    if len(targets) != 1:
        raise RuntimeError(
            f"SCM 파일({'/'.join(SCM_EXTENSIONS)})은 1개만 있어야 합니다. 현재 {len(targets)}개: "
            + ", ".join(p.name for p in targets))
    return targets[0]


def _name_key(text: str) -> str:
    return re.sub(r"[\s_\-]+", "", text).lower()


def is_forwarder_file(path: Path) -> bool:
    "포워더 파일 조건: 엑셀 확장자 + 이름에 'Cargo Tracking' 포함 + Excel 임시파일(~$) 아님 + SCM 아님"
    return (path.suffix.lower() in FORWARDER_EXTENSIONS
            and not path.name.startswith("~$")
            and _name_key(FORWARDER_NAME_KEYWORD) in _name_key(path.stem)
            and not is_scm_file(path))


def is_scm_file(path: Path) -> bool:
    '감시 폴더 안에 SCM 파일이 같이 있어도 포워더 후보로 보지 않는다.'
    if SCM_FILE_OVERRIDE is not None and path.resolve() == SCM_FILE_OVERRIDE:
        return True
    return path.name.startswith(SCM_PREFIX)


def check_scm_not_open(path: Path) -> None:
    "Excel에서 열려 있으면 Windows가 쓰기 열기를 막는다 → 즉시 '대기' 처리"
    try:
        with open(path, "r+b"):
            pass
    except PermissionError as exc:
        raise ScmBusyError(f"SCM 파일이 Excel에서 열려 있습니다: {path.name}") from exc
    lock_owner = path.with_name("~$" + path.name[2:]) if len(path.name) > 2 else None
    if lock_owner and lock_owner.exists():
        log.info('[안내] Excel 잠금 흔적 파일이 있습니다(%s). 쓰기 확인은 통과했으므로 계속합니다.', lock_owner.name)


class FileLock:
    '프로세스 간 잠금(Windows msvcrt / 그 외 fcntl). 프로세스가 죽으면 OS가 자동 해제.'

    def __init__(self, path: Path) -> None:
        self.path = path
        self.handle = None

    def acquire(self, timeout: float) -> bool:
        self.path.parent.mkdir(parents=True, exist_ok=True)
        self.handle = open(self.path, "a+b")
        deadline = time.time() + timeout
        while True:
            try:
                if os.name == "nt":
                    import msvcrt
                    self.handle.seek(0)
                    msvcrt.locking(self.handle.fileno(), msvcrt.LK_NBLCK, 1)
                else:
                    import fcntl
                    fcntl.flock(self.handle.fileno(), fcntl.LOCK_EX | fcntl.LOCK_NB)
                return True
            except OSError:
                if time.time() >= deadline:
                    self.handle.close()
                    self.handle = None
                    return False
                time.sleep(1)

    def release(self) -> None:
        if not self.handle:
            return
        try:
            if os.name == "nt":
                import msvcrt
                self.handle.seek(0)
                msvcrt.locking(self.handle.fileno(), msvcrt.LK_UNLCK, 1)
            else:
                import fcntl
                fcntl.flock(self.handle.fileno(), fcntl.LOCK_UN)
        except OSError:
            pass
        self.handle.close()
        self.handle = None


def make_backup(scm_path: Path, backup_dir: Path = None) -> Path:
    backup_dir = backup_dir or BACKUP_DIR
    backup_dir.mkdir(parents=True, exist_ok=True)
    stamp = dt.datetime.now().strftime("%Y%m%d_%H%M%S")
    dest = backup_dir / f"{scm_path.stem}_신고계획전_{stamp}{scm_path.suffix}"
    shutil.copy2(scm_path, dest)
    backups = sorted(backup_dir.glob(f"*_신고계획전_*{scm_path.suffix}"), key=lambda p: p.stat().st_mtime)
    for old in backups[:-BACKUP_KEEP]:
        try:
            old.unlink()
        except OSError:
            pass
    return dest


def verify_saved_file(path: Path, require_vba: bool) -> None:
    with zipfile.ZipFile(path) as zf:
        bad = zf.testzip()
        if bad:
            raise RuntimeError(f"저장 파일 손상(zip 항목 {bad})")
        names = set(zf.namelist())
        if "xl/workbook.xml" not in names:
            raise RuntimeError('저장 파일에 workbook.xml이 없습니다')
        if require_vba and "xl/vbaProject.bin" not in names:
            raise RuntimeError('저장 파일에 매크로(vbaProject.bin)가 없습니다')


# ============================================================
# 8. 포워더 파일 읽기 (Adapter: 포워더 공통 양식)
# ============================================================
class StandardForwarderAdapter:
    "A·B·C사 공통 양식('Tracking' 시트). 헤더가 맞는 시트를 찾아 읽는다.\n    업체별 양식이 달라지면 이 클래스를 상속해 추가한다."
    name = '포워더 공통 양식(Tracking)'

    @staticmethod
    def header_matches(headers: list[Any]) -> bool:
        def h(col):
            v = headers[col - 1] if col - 1 < len(headers) else None
            return clean_text(str(v)).upper() if v is not None else ""
        return all(h(col) == clean_text(text).upper() for col, text in FWD_EXPECTED_HEADERS.items())

    def read(self, excel: ExcelSession, path: Path) -> list[ForwarderRow]:
        wb = excel.open(path, read_only=True)
        try:
            count = int(com_call(lambda: wb.Worksheets.Count, '시트 수'))
            names = [str(com_call(lambda i=i: wb.Worksheets(i).Name, '시트 이름')) for i in range(1, count + 1)]
            target = next((n for n in names if n.strip().lower() == FORWARDER_SHEET.lower()), None)
            if target is None:
                raise InvalidForwarderFile(
                    f"포워더 파일에 '{FORWARDER_SHEET}' 시트가 없습니다. 현재 시트: {', '.join(names)}")
            ws = com_call(lambda: wb.Worksheets(target), 'Tracking 시트')
            headers = _as_2d(com_call(
                lambda: ws.Range(f"A1:{col_letter(FWD_LAST_READ_COL)}1").Value, '헤더'))[0]
            if not self.header_matches(headers):
                wrong = [f"{col_letter(c)}1={display(headers[c - 1])}(기대: {t})"
                         for c, t in FWD_EXPECTED_HEADERS.items()
                         if clean_text(str(headers[c - 1] or "")).upper() != clean_text(t).upper()]
                raise InvalidForwarderFile(f"'{FORWARDER_SHEET}' 시트 헤더가 양식과 다릅니다: " + "; ".join(wrong))
            sheet_name = target
            last_row = int(com_call(lambda: ws.Cells(ws.Rows.Count, FWD_KEY_COL).End(XL_UP).Row, '마지막 행'))
            rows: list[ForwarderRow] = []
            if last_row >= FWD_FIRST_DATA_ROW:
                values = _as_2d(com_call(lambda: ws.Range(
                    f"A{FWD_FIRST_DATA_ROW}:{col_letter(FWD_LAST_READ_COL)}{last_row}").Value, '데이터 읽기'))
                for offset, row_values in enumerate(values):
                    r = ForwarderRow(FWD_FIRST_DATA_ROW + offset, list(row_values))
                    if r.key:
                        rows.append(r)
            log.info("  포워더 시트 '%s', %d~%d행, B/L %d건", sheet_name, FWD_FIRST_DATA_ROW, last_row, len(rows))
            if not rows:
                raise InvalidForwarderFile('포워더 파일에 B/L-No.가 있는 행이 없습니다.')
            return rows
        finally:
            try:
                wb.Close(SaveChanges=False)
            except Exception:
                pass


ADAPTERS = [StandardForwarderAdapter()]


# ============================================================
# 9. 파일 1개 처리 (읽기 → 계획 → 쓰기 → 검증 → 백업 → 저장)
# ============================================================
@dataclass
class JobResult:
    status: str            # success | busy | invalid | failed
    message: str = ""


def process_file(fwd_path: Path, dry_run: bool = False, scm_dir: Path = None,
                 backup_dir: Path = None, lock_file: Path = None,
                 session_factory: Callable[[], ExcelSession] = ExcelSession,
                 on_session: Callable[[ExcelSession], None] | None = None) -> JobResult:
    timer = StepTimer()
    fwd_path = Path(fwd_path).resolve()
    if scm_dir is not None:
        scm_dir = Path(scm_dir).resolve()
    log.info("=" * 70)
    log.info('처리 시작 | 포워더 파일=%s%s', fwd_path.name, ' | 시험 실행(저장 안 함)' if dry_run else "")
    lock = FileLock(lock_file or SCM_LOCK_FILE)
    scm_path = None
    backup_path = None
    save_started = False
    try:
        with timer.step('파일 안정화 확인'):
            wait_until_stable(fwd_path)
        with timer.step('SCM 파일 확인'):
            scm_path = locate_scm_file(scm_dir)
            log.info('  SCM 파일=%s', scm_path.name)
            check_scm_not_open(scm_path)
        with timer.step('SCM 쓰기 잠금'):
            if not lock.acquire(LOCK_WAIT_SEC):
                raise ScmBusyError('다른 자동화(인보이스 등)가 SCM을 사용 중입니다.')
        scm_mtime_before = scm_path.stat().st_mtime_ns

        with session_factory() as excel:
            if on_session:
                on_session(excel)
            with timer.step('포워더 데이터 읽기'):
                fwd_rows = ADAPTERS[0].read(excel, fwd_path)
            with timer.step('SCM 파일 열기'):
                blank_wb = com_call(lambda: excel.app.Workbooks.Add(), '빈 통합문서')
                excel.set_calculation(XL_CALC_MANUAL)
                scm_wb = excel.open(scm_path, read_only=False)
                com_call(lambda: blank_wb.Close(SaveChanges=False), '빈 통합문서 닫기')
                if com_call(lambda: scm_wb.ReadOnly, '읽기전용 확인'):
                    raise ScmBusyError('SCM 파일이 읽기 전용으로 열렸습니다(다른 곳에서 사용 중).')
                ws = com_call(lambda: scm_wb.Worksheets(TARGET_SHEET), '신고 계획 시트')

            with timer.step('SCM 데이터 읽기'):
                headers = _as_2d(com_call(lambda: ws.Range(
                    f"{col_letter(SCM_FIRST_COL)}1:{col_letter(SCM_LAST_COL)}1").Value, 'SCM 헤더'))[0]
                wrong = [f"{col_letter(c)}1={display(headers[c - SCM_FIRST_COL])}(기대: {t})"
                         for c, t in SCM_EXPECTED_HEADERS.items()
                         if clean_text(str(headers[c - SCM_FIRST_COL] or "")) != t]
                if wrong:
                    raise DataRuleError("SCM '신고 계획' 헤더가 예상과 다릅니다: " + "; ".join(wrong))
                last_row = int(com_call(lambda: ws.Cells(ws.Rows.Count, KEY_COL).End(XL_UP).Row, 'SCM 마지막 행'))
                if last_row < SCM_FIRST_DATA_ROW:
                    raise DataRuleError("SCM '신고 계획'에 데이터 행이 없습니다.")
                scm_values = _as_2d(com_call(lambda: ws.Range(
                    f"{col_letter(SCM_FIRST_COL)}{SCM_FIRST_DATA_ROW}:{col_letter(SCM_LAST_COL)}{last_row}").Value,
                    'SCM 데이터'))
                log.info('  SCM 신고 계획 %d~%d행', SCM_FIRST_DATA_ROW, last_row)

            with timer.step('B/L 비교'):
                plan = make_plan(fwd_rows, scm_values)
            report_plan(plan)

            if not plan.has_writes:
                ws = scm_wb = blank_wb = None
                log.info('변경 사항이 없어 SCM을 저장하지 않습니다.')
                summarize(fwd_path, scm_path, plan, timer, saved=False)
                return JobResult("success", '변경 없음')
            if dry_run:
                ws = scm_wb = blank_wb = None
                log.info('시험 실행이므로 SCM에 쓰지 않습니다.')
                summarize(fwd_path, scm_path, plan, timer, saved=False)
                return JobResult("success", '시험 실행')

            new_first = last_row + 1
            new_last = last_row + len(plan.new_rows)
            with timer.step('데이터 입력'):
                write_plan(ws, plan, last_row)
            with timer.step('입력 결과 검증'):
                verify_written(ws, plan, scm_values, last_row, new_first, new_last)
            with timer.step('서식 적용'):
                apply_red(ws, plan, new_first, new_last)

            with timer.step('SCM 백업'):
                backup_path = make_backup(scm_path, backup_dir)
                log.info('  백업=%s', backup_path.name)
            with timer.step('수식 계산'):
                excel.set_calculation(XL_CALC_AUTOMATIC)
            with timer.step('저장'):
                save_started = True
                com_call(lambda: scm_wb.Save(), '저장')
            ws = scm_wb = blank_wb = None
        with timer.step('저장 파일 검증'):
            if scm_path.stat().st_mtime_ns == scm_mtime_before:
                raise RuntimeError('저장 후에도 SCM 파일 수정 시각이 바뀌지 않았습니다.')
            verify_saved_file(scm_path, require_vba=scm_path.suffix.lower() == ".xlsm")
        summarize(fwd_path, scm_path, plan, timer, saved=True, backup=backup_path)
        return JobResult("success", '저장 완료')

    except ScmBusyError as exc:
        log.warning('[대기] %s → %d초 후 다시 시도', exc, BUSY_RETRY_SEC)
        return JobResult("busy", str(exc))
    except (InvalidForwarderFile, DataRuleError) as exc:
        log.error('[처리 중단] %s', exc)
        log.error('  SCM은 변경되지 않았습니다.')
        return JobResult("invalid" if isinstance(exc, InvalidForwarderFile) else "failed", str(exc))
    except Exception as exc:
        log.error('[처리 실패] %s: %s', type(exc).__name__, exc)
        log.error(traceback.format_exc())
        if save_started and backup_path and scm_path:
            restore_if_damaged(scm_path, backup_path)
        else:
            log.error('  저장 전에 중단되어 SCM은 변경되지 않았습니다.')
        return JobResult("failed", f"{type(exc).__name__}: {exc}")
    finally:
        lock.release()
        log.info('전체 소요 시간: %.2f초', timer.total)


def restore_if_damaged(scm_path: Path, backup_path: Path) -> None:
    try:
        verify_saved_file(scm_path, require_vba=scm_path.suffix.lower() == ".xlsm")
        log.error('  저장 단계 오류였으나 SCM 파일 검사는 통과했습니다. 내용을 확인하세요. 백업: %s', backup_path)
    except Exception as exc:
        log.error('  SCM 파일 이상(%s) → 백업으로 복원합니다.', exc)
        try:
            shutil.copy2(backup_path, scm_path)
            log.error('  복원 완료: %s → %s', backup_path.name, scm_path.name)
        except Exception as exc2:
            log.critical('  자동 복원 실패(%s). 수동 복원 필요: %s 를 %s 로 복사', exc2, backup_path, scm_path)


def write_plan(ws, plan: Plan, last_row: int) -> None:
    by_row: dict[int, dict[int, Any]] = {}
    for c in plan.changes:
        by_row.setdefault(c.row, {})[c.col] = c.new
    for row, cols in sorted(by_row.items()):
        for start, end in _row_runs(list(cols)):
            vals = tuple(to_excel_value(cols[c]) for c in range(start, end + 1))
            if start == end:
                addr = f"{col_letter(start)}{row}"
                payload = vals[0]
            else:
                addr = f"{col_letter(start)}{row}:{col_letter(end)}{row}"
                payload = (vals,)
            com_call(lambda a=addr, v=payload: setattr(ws.Range(a), "Value2", v), f"쓰기 {addr}")
        for col, value in cols.items():
            if is_date_value(value):
                ensure_date_format(ws, f"{col_letter(col)}{row}", col)

    if not plan.new_rows:
        return
    first, last = last_row + 1, last_row + len(plan.new_rows)
    target = f"{col_letter(SCM_FIRST_COL)}{first}:{col_letter(SCM_LAST_COL)}{last}"
    existing = _as_2d(com_call(lambda: ws.Range(target).Value, '신규 행 빈칸 확인'))
    if any(v not in (None, "") for row in existing for v in row):
        raise DataRuleError(f"신규 행 위치 {target}에 이미 값이 있습니다(H열이 빈 행이 있는지 확인).")
    source = f"{col_letter(SCM_FIRST_COL)}{last_row}:{col_letter(SCM_LAST_COL)}{last_row}"
    for row in range(first, last + 1):
        dest = f"{col_letter(SCM_FIRST_COL)}{row}:{col_letter(SCM_LAST_COL)}{row}"
        com_call(lambda d=dest: ws.Range(source).Copy(ws.Range(d)), f"신규 행 서식·수식 복사 {row}행")
    clear_addr = ",".join(f"{col_letter(c)}{first}:{col_letter(c)}{last}" for c in SCM_CLEAR_COLS_ON_NEW_ROW)
    com_call(lambda: ws.Range(clear_addr).ClearContents(), '신규 행 값 열 비우기')
    try:
        com_call(lambda: ws.Range(target).ClearComments(), '신규 행 메모 제거')
    except Exception:
        log.warning('  신규 행 메모 제거 실패(계속 진행)')
    data = tuple(tuple(to_excel_value(v) for v in r.data) for r in plan.new_rows)
    data_addr = f"{col_letter(DATA_FIRST_COL)}{first}:{col_letter(DATA_LAST_COL)}{last}"
    com_call(lambda: setattr(ws.Range(data_addr), "Value2", data), '신규 행 D:P 쓰기')
    for k, r in enumerate(plan.new_rows):
        for col in range(DATA_FIRST_COL, DATA_LAST_COL + 1):
            if is_date_value(r.scm_value(col)):
                ensure_date_format(ws, f"{col_letter(col)}{first + k}", col)


def ensure_date_format(ws, addr: str, col: int) -> None:
    "날짜를 일련번호로 쓰므로, 셀이 '일반' 서식이면 숫자(46350)로 보인다 → 날짜 서식을 붙인다."
    fmt = com_call(lambda: ws.Range(addr).NumberFormat, f"서식 확인 {addr}")
    if str(fmt) in ("General", 'G/표준'):
        com_call(lambda: setattr(ws.Range(addr), "NumberFormat",
                                 DATE_FORMAT_BY_COL.get(col, DEFAULT_DATE_FORMAT)), f"날짜 서식 {addr}")


def verify_written(ws, plan: Plan, before: list[list[Any]], last_row: int, new_first: int, new_last: int) -> None:
    "쓴 뒤 B:T 전체를 한 번 더 읽어 '계획한 셀만, 계획한 값으로' 바뀌었는지 확인."
    end_row = max(last_row, new_last)
    after = _as_2d(com_call(lambda: ws.Range(
        f"{col_letter(SCM_FIRST_COL)}{SCM_FIRST_DATA_ROW}:{col_letter(SCM_LAST_COL)}{end_row}").Value, '검증 읽기'))
    expected = {(c.row, c.col): c.new for c in plan.changes}
    problems: list[str] = []
    date_warnings: list[str] = []
    for i in range(last_row - SCM_FIRST_DATA_ROW + 1):
        row = SCM_FIRST_DATA_ROW + i
        for col in range(SCM_FIRST_COL, SCM_LAST_COL + 1):
            if col in SCM_FORMULA_COLS:
                continue
            want = expected.get((row, col), before[i][col - SCM_FIRST_COL])
            got = after[i][col - SCM_FIRST_COL]
            if not values_equal(got, want):
                problems.append(f"{col_letter(col)}{row}: 기대 {display(want)} / 실제 {display(got)}")
            elif (row, col) in expected and is_date_value(want) and not is_date_value(got):
                date_warnings.append(f"{col_letter(col)}{row}")
    for k, r in enumerate(plan.new_rows):
        row = new_first + k
        got_row = after[row - SCM_FIRST_DATA_ROW]
        for col in range(DATA_FIRST_COL, DATA_LAST_COL + 1):
            want = r.scm_value(col)
            got = got_row[col - SCM_FIRST_COL]
            if not values_equal(got, want):
                problems.append(f"신규 {col_letter(col)}{row}: 기대 {display(want)} / 실제 {display(got)}")
        for col in SCM_CLEAR_COLS_ON_NEW_ROW:
            if not is_blank(got_row[col - SCM_FIRST_COL]):
                problems.append(f"신규 {col_letter(col)}{row}: 비어 있어야 함 / 실제 {display(got_row[col - SCM_FIRST_COL])}")
    if plan.new_rows:
        formulas = _as_2d(com_call(lambda: ws.Range(
            f"{col_letter(SCM_FIRST_COL)}{new_first}:{col_letter(SCM_LAST_COL)}{new_last}").Formula, '신규 행 수식'))
        for k, frow in enumerate(formulas):
            for col in SCM_FORMULA_COLS:
                f = frow[col - SCM_FIRST_COL]
                if not (isinstance(f, str) and f.startswith("=")):
                    problems.append(f"신규 {col_letter(col)}{new_first + k}: 수식이 없습니다")
                elif f"{new_first + k}" not in f:
                    problems.append(f"신규 {col_letter(col)}{new_first + k}: 수식이 자기 행을 참조하지 않습니다 ({f[:60]})")
    if date_warnings:
        log.warning('  [확인 필요] 날짜를 썼지만 날짜 서식으로 보이지 않는 셀: %s', ", ".join(date_warnings))
    if problems:
        raise RuntimeError('입력 결과 검증 실패(저장하지 않음):\n    ' + "\n    ".join(problems[:30]))
    log.info('  검증 통과: 변경 셀 %d, 신규 행 %d, 그 밖의 셀 변화 없음', len(plan.changes), len(plan.new_rows))


def apply_red(ws, plan: Plan, new_first: int, new_last: int) -> None:
    addrs = [f"{col_letter(c.col)}{c.row}" for c in sorted(plan.changes, key=lambda c: (c.row, c.col))]
    if plan.new_rows:
        addrs.append(f"{col_letter(DATA_FIRST_COL)}{new_first}:{col_letter(DATA_LAST_COL)}{new_last}")
    for chunk in _address_chunks(addrs):
        com_call(lambda a=chunk: setattr(ws.Range(a).Font, "Color", RED), '빨간 글씨')


def report_plan(plan: Plan) -> None:
    log.info('  판정: 포워더 B/L %d = 완료 제외 %d + 일정 없음 제외 %d + 관리 대상 %d',
             plan.forwarder_total, plan.done_count, plan.no_schedule_count, plan.managed_count)
    for c in plan.changes:
        log.info('  [변경] %s %s%d %s: %s → %s', c.bl, col_letter(c.col), c.row,
                 SCM_EXPECTED_HEADERS[c.col], display(c.old), display(c.new))
    for r in plan.new_rows:
        log.info('  [신규] %s (포워더 %d행)', r.col(FWD_KEY_COL), r.row)
    for k, rows in plan.scm_duplicates.items():
        log.info('  [안내] SCM 중복 B/L %s: %s행', k, ", ".join(map(str, rows)))
    for w in plan.blank_warnings:
        log.warning('  [확인 필요] %s', w)
    for m in plan.done_missing:
        log.warning("  [확인 필요] '완료'인데 SCM에 없는 B/L(등록하지 않음): %s", m)


def summarize(fwd_path: Path, scm_path: Path, plan: Plan, timer: StepTimer, saved: bool,
              backup: Path | None = None) -> None:
    text = (
        f"\n[처리 완료] {fwd_path.name} → {scm_path.name}\n"
        f"  기존 B/L 변경 행: {plan.changed_rows}\n"
        f"  변경 셀: {len(plan.changes)}\n"
        f"  신규 B/L: {len(plan.new_rows)}\n"
        f"  제외(완료): {plan.done_count}\n"
        f"  제외(ETD/ETA 없음): {plan.no_schedule_count}\n"
        f"  확인 필요: {len(plan.blank_warnings) + len(plan.done_missing)}\n"
        f"  저장: {'예' if saved else '아니오'}{' (백업 ' + backup.name + ')' if backup else ''}"
    )
    log.info(text)


# ============================================================
# 10. 폴더 감시 · 작업 큐 · 처리 기록
# ============================================================
def wait_until_stable(path: Path) -> None:
    start = time.time()
    previous = None
    stable_since = None
    while time.time() - start < FILE_WAIT_TIMEOUT_SEC:
        try:
            st = path.stat()
            current = (st.st_size, st.st_mtime_ns)
        except FileNotFoundError as exc:
            raise InvalidForwarderFile(f"파일이 사라졌습니다: {path.name}") from exc
        except OSError:
            time.sleep(1)
            continue
        if current[0] > 0 and current == previous:
            if stable_since is None:
                stable_since = time.time()
            if time.time() - stable_since >= FILE_STABLE_SECONDS:
                try:
                    with open(path, "rb"):
                        return
                except OSError:
                    pass
        else:
            previous, stable_since = current, None
        time.sleep(0.5)
    raise ScmBusyError(f"파일 저장 완료를 확인하지 못했습니다(복사 중이거나 열려 있음): {path.name}")


_NAME_DATE_RE = re.compile(r"(20\d{2})[.\-_ ]?(\d{1,2})[.\-_ ]?(\d{1,2})")


def file_order_key(path: Path) -> tuple:
    '파일명 날짜(예: 2026.12.01) → 없으면 수정 시각. 같은 날짜면 수정 시각 순.'
    st = path.stat()
    m = _NAME_DATE_RE.search(path.stem)
    name_date = None
    if m:
        try:
            name_date = dt.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        except ValueError:
            name_date = None
    if name_date is None:
        name_date = dt.date.fromtimestamp(st.st_mtime)
    return (name_date.isoformat(), st.st_mtime_ns)


def forwarder_group(path: Path) -> str:
    "파일명 괄호 안 업체 표기(예: 'A사'). 없으면 날짜·숫자를 뺀 파일명."
    m = _FORWARDER_NAME_RE.search(path.stem)
    if m:
        return clean_text(m.group(1)).upper()
    return clean_text(re.sub(r"[\d.\-_()]+", " ", path.stem)).upper()


def file_signature(path: Path) -> str:
    st = path.stat()
    return f"{path.name.lower()}|{st.st_size}|{st.st_mtime_ns}"


class StateStore:
    def __init__(self, path: Path) -> None:
        self.path = path
        self.lock = threading.Lock()
        self.data: dict[str, Any] = {"files": {}, "last_success_by_group": {}}
        if path.exists():
            try:
                self.data = json.loads(path.read_text(encoding="utf-8"))
                self.data.setdefault("files", {})
                self.data.setdefault("last_success_by_group", {})
            except Exception:
                broken = path.with_suffix(".broken.json")
                shutil.copy2(path, broken)
                log.warning('처리 기록 파일을 읽지 못해 새로 시작합니다(기존 파일은 %s로 보관)', broken.name)

    def get(self, sig: str) -> dict | None:
        with self.lock:
            return self.data["files"].get(sig)

    def put(self, sig: str, **values) -> None:
        with self.lock:
            rec = self.data["files"].setdefault(sig, {})
            rec.update(values)
            rec["updated"] = dt.datetime.now().isoformat(timespec="seconds")
            self._save()

    def set_last_success(self, group: str, order: tuple) -> None:
        with self.lock:
            by_group = self.data["last_success_by_group"]
            cur = by_group.get(group)
            if cur is None or list(order) > cur:
                by_group[group] = list(order)
            self._save()

    def last_success(self, group: str) -> list | None:
        with self.lock:
            return self.data["last_success_by_group"].get(group)

    def _save(self) -> None:
        tmp = self.path.with_suffix(".tmp")
        tmp.write_text(json.dumps(self.data, ensure_ascii=False, indent=1), encoding="utf-8")
        os.replace(tmp, self.path)


class Watcher:
    def __init__(self, folder: Path, state: StateStore) -> None:
        self.folder = folder
        self.state = state
        self.jobs: "queue.Queue[Path]" = queue.Queue()
        self.pending: set[str] = set()
        self.pending_lock = threading.Lock()
        self.wakeup = threading.Event()
        self.stop = threading.Event()
        self.current_job: dict[str, Any] = {}

    def candidate_files(self) -> list[Path]:
        try:
            files = [p for p in self.folder.iterdir() if p.is_file() and is_forwarder_file(p)]
        except OSError as exc:
            log.warning('감시 폴더를 읽지 못했습니다(이번 주기 건너뜀): %s', exc)
            return []
        return files

    def scan(self) -> None:
        now = time.time()
        due: list[tuple[tuple, Path, str]] = []
        for p in self.candidate_files():
            try:
                sig = file_signature(p)
                order = file_order_key(p)
            except OSError:
                continue
            rec = self.state.get(sig)
            if rec is None:
                due.append((order, p, sig))
            elif rec.get("status") in ("failed", "busy") and rec.get("attempts", 0) < MAX_ATTEMPTS \
                    and now >= rec.get("next_try", 0):
                due.append((order, p, sig))
        if not due:
            return
        groups: dict[str, list[tuple[tuple, Path, str]]] = {}
        for item in due:
            groups.setdefault(forwarder_group(item[1]), []).append(item)
        for group, items in sorted(groups.items()):
            items.sort(key=lambda x: x[0])
            newest = items[-1]
            for order, p, sig in items[:-1]:
                if self.state.get(sig) is None:
                    self.state.put(sig, status="skipped", file=p.name, reason='같은 업체의 더 최신 파일이 있어 건너뜀')
                    log.info('[건너뜀] %s: 같은 업체(%s)의 더 최신 파일 %s이 있습니다.', p.name, group, newest[1].name)
            order, p, sig = newest
            last = self.state.last_success(group)
            if last is not None and list(order) < last:
                if self.state.get(sig) is None:
                    self.state.put(sig, status="skipped", file=p.name, reason='이미 반영한 파일보다 오래됨')
                    log.info('[건너뜀] %s: %s의 더 최신 파일을 이미 반영했습니다.', p.name, group)
                continue
            self.enqueue(p)

    def enqueue(self, path: Path) -> None:
        key = str(path).lower()
        with self.pending_lock:
            if key in self.pending:
                return
            self.pending.add(key)
        self.jobs.put(path)

    def worker(self) -> None:
        import pythoncom
        pythoncom.CoInitialize()
        try:
            while not self.stop.is_set():
                try:
                    path = self.jobs.get(timeout=1)
                except queue.Empty:
                    continue
                try:
                    self.run_job(path)
                finally:
                    with self.pending_lock:
                        self.pending.discard(str(path).lower())
        finally:
            pythoncom.CoUninitialize()

    def run_job(self, path: Path) -> None:
        if not path.exists():
            return
        try:
            wait_until_stable(path)
            sig = file_signature(path)
            order = file_order_key(path)
        except Exception as exc:
            log.warning('[대기] %s: %s', path.name, exc)
            return
        rec = self.state.get(sig) or {}
        if rec.get("status") in ("success", "invalid", "skipped"):
            return
        attempts = rec.get("attempts", 0)
        self.current_job = {"started": time.time(), "session": None}
        result = process_file(path, scm_dir=SCM_DIR, backup_dir=BACKUP_DIR, lock_file=SCM_LOCK_FILE,
                              on_session=lambda s: self.current_job.__setitem__("session", s))
        self.current_job = {}
        if result.status == "success":
            self.state.put(sig, status="success", file=path.name, message=result.message)
            self.state.set_last_success(forwarder_group(path), order)
        elif result.status == "busy":
            self.state.put(sig, status="busy", file=path.name, attempts=attempts,
                           next_try=time.time() + BUSY_RETRY_SEC, message=result.message)
        elif result.status == "invalid":
            self.state.put(sig, status="invalid", file=path.name, message=result.message)
            log.error('[제외] %s: 포워더 양식이 아니거나 내용 오류라 다시 시도하지 않습니다.', path.name)
        else:
            attempts += 1
            self.state.put(sig, status="failed", file=path.name, attempts=attempts,
                           next_try=time.time() + RETRY_DELAY_SEC, message=result.message)
            if attempts < MAX_ATTEMPTS:
                log.error('[재시도 예정] %s: %d/%d회 실패, %d분 후 다시 시도', path.name, attempts,
                          MAX_ATTEMPTS, RETRY_DELAY_SEC // 60)
            else:
                log.error('[최종 실패] %s: %d회 실패. 원인을 해결한 뒤 파일을 다시 저장(덮어쓰기)하면 재처리됩니다.',
                          path.name, MAX_ATTEMPTS)

    def job_guard(self) -> None:
        while not self.stop.is_set():
            time.sleep(5)
            job = self.current_job
            if job and time.time() - job.get("started", time.time()) > JOB_TIMEOUT_SEC:
                session = job.get("session")
                log.error('작업이 %d초를 넘어 Excel을 강제 종료합니다.', JOB_TIMEOUT_SEC)
                if session:
                    session.kill()
                job["started"] = time.time()

    def run(self) -> None:
        threading.Thread(target=self.worker, name="excel-worker", daemon=True).start()
        threading.Thread(target=self.job_guard, name="job-guard", daemon=True).start()
        observer = None
        try:
            from watchdog.events import FileSystemEventHandler
            from watchdog.observers import Observer

            watcher = self

            class Handler(FileSystemEventHandler):
                def on_any_event(self, event):
                    if event.is_directory or event.event_type not in ("created", "moved", "modified"):
                        return
                    p = Path(getattr(event, "dest_path", "") or event.src_path)
                    if is_forwarder_file(p):
                        watcher.wakeup.set()

            observer = Observer()
            observer.schedule(Handler(), str(self.folder), recursive=False)
            observer.start()
        except Exception as exc:
            log.warning('watchdog 감시를 시작하지 못했습니다(%s). %d초 주기 점검만 사용합니다.', exc, SCAN_INTERVAL_SEC)
        try:
            while True:
                try:
                    self.scan()
                except Exception:
                    log.error('폴더 점검 오류(감시는 계속):\n%s', traceback.format_exc())
                self.wakeup.wait(SCAN_INTERVAL_SEC)
                if self.wakeup.is_set():
                    self.wakeup.clear()
                    time.sleep(FILE_STABLE_SECONDS)
        except KeyboardInterrupt:
            log.info('자동화 프로그램을 종료합니다.')
        finally:
            self.stop.set()
            if observer:
                observer.stop()
                observer.join()


# ============================================================
# 11. 시작
# ============================================================
def configure_paths(scm_dir: str | None, tracking_dir: str | None, scm_file: str | None = None) -> None:
    '테스트용 위치 지정(--scm-dir, --tracking-dir, --scm-file). 백업·로그·잠금·처리기록 위치도 함께 바뀐다.'
    global SCM_DIR, TRACKING_DIR, BACKUP_DIR, LOG_DIR, STATE_FILE, SCM_LOCK_FILE, SCM_FILE_OVERRIDE
    if scm_file:
        SCM_FILE_OVERRIDE = Path(scm_file).resolve()
        scm_dir = scm_dir or str(SCM_FILE_OVERRIDE.parent)
    if scm_dir:
        SCM_DIR = Path(scm_dir).resolve()
        BACKUP_DIR = SCM_DIR / '자동화_백업'
        SCM_LOCK_FILE = SCM_DIR / "scm_write.lock"
    if tracking_dir:
        TRACKING_DIR = Path(tracking_dir).resolve()
        LOG_DIR = TRACKING_DIR / '자동화_로그'
        STATE_FILE = LOG_DIR / '처리기록_cargo_tracking.json'


def setup_logging() -> None:
    LOG_DIR.mkdir(parents=True, exist_ok=True)
    fmt = logging.Formatter("%(asctime)s [%(levelname)s] %(message)s")
    fh = logging.handlers.RotatingFileHandler(LOG_DIR / LOG_FILE_NAME, maxBytes=5 * 1024 * 1024,
                                              backupCount=10, encoding="utf-8")
    fh.setFormatter(fmt)
    ch = logging.StreamHandler(sys.stdout)
    ch.setFormatter(fmt)
    log.setLevel(logging.INFO)
    log.handlers[:] = [fh, ch]
    log.propagate = False


def main() -> int:
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass
    parser = argparse.ArgumentParser(description='SCM Cargo Tracking Automation v2 (신고 계획)')
    parser.add_argument("--once", metavar='포워더파일', help='파일 1개만 처리하고 종료')
    parser.add_argument("--dry-run", action="store_true", help='변경 예정 내역만 기록하고 SCM은 저장하지 않음')
    parser.add_argument("--scm-dir", help='테스트용 SCM 폴더(기본: 바탕화면\\컨테이너 이송)')
    parser.add_argument("--tracking-dir", help='테스트용 감시 폴더(기본: 바탕화면\\Cargo Tracking)')
    parser.add_argument("--scm-file", help='SCM 파일을 직접 지정(테스트용, 파일 이름 규칙 무시)')
    args = parser.parse_args()

    test_run = TEST_MODE and not any((args.once, args.scm_dir, args.tracking_dir, args.scm_file))
    if test_run:
        here = Path(__file__).resolve().parent
        configure_paths(None, str(here), str(here / TEST_SCM_FILE_NAME))
    else:
        configure_paths(args.scm_dir, args.tracking_dir, args.scm_file)
    setup_logging()
    try:
        import pythoncom  # noqa: F401
        import win32com.client  # noqa: F401
    except ImportError:
        print('pywin32가 설치되어 있지 않습니다. 명령 프롬프트에서 실행하세요:\n  py -m pip install -r requirements.txt')
        return 2

    if test_run:
        if SCM_FILE_OVERRIDE is None or not SCM_FILE_OVERRIDE.is_file():
            print(f"[테스트 모드] SCM 테스트 파일이 없습니다: {SCM_FILE_OVERRIDE}")
            print(f"  코드와 같은 폴더에 '{TEST_SCM_FILE_NAME}'을 넣어 주세요.")
            return 2
        candidates = [p for p in TRACKING_DIR.iterdir() if p.is_file() and is_forwarder_file(p)]
        if not candidates:
            others = sorted(p.name for p in TRACKING_DIR.iterdir()
                            if p.is_file() and p.suffix.lower() in FORWARDER_EXTENSIONS and not p.name.startswith("~$"))
            print(f"[테스트 모드] 이름에 '{FORWARDER_NAME_KEYWORD}'가 들어간 포워더 파일이 없습니다: {TRACKING_DIR}")
            if others:
                print('  이 폴더의 엑셀 파일(포워더 파일로 보지 않음):')
                for name in others:
                    print(f"    {name}")
            return 2
        latest: dict[str, Path] = {}
        for p in sorted(candidates, key=file_order_key):
            latest[forwarder_group(p)] = p
        print(f"[테스트 모드] SCM 파일 : {SCM_FILE_OVERRIDE.name} (직접 수정·저장)")
        for group, p in sorted(latest.items()):
            print(f"[테스트 모드] 포워더 {group}: {p.name}")
        skipped = len(candidates) - len(latest)
        if skipped:
            print(f"[테스트 모드] 같은 업체의 이전 날짜 파일 {skipped}개는 건너뜁니다.")
        global FILE_STABLE_SECONDS
        FILE_STABLE_SECONDS = 1.0
        import pythoncom
        pythoncom.CoInitialize()
        codes = []
        try:
            for group, p in sorted(latest.items()):
                result = process_file(p, scm_dir=SCM_DIR, backup_dir=BACKUP_DIR, lock_file=SCM_LOCK_FILE)
                codes.append(0 if result.status == "success" else (3 if result.status == "busy" else 1))
        finally:
            pythoncom.CoUninitialize()
        return max(codes) if codes else 0
    if args.once:
        FILE_STABLE_SECONDS = 1.0
        once_path = Path(args.once)
        if not once_path.is_file():
            folder = once_path.parent if str(once_path.parent) not in ("", ".") else Path.cwd()
            found = sorted(p.name for p in folder.glob("*") if p.suffix.lower() in FORWARDER_EXTENSIONS
                           and not p.name.startswith("~$")) if folder.exists() else []
            print(f"[오류] 포워더 파일을 찾을 수 없습니다: {once_path}")
            print('  파일 이름(띄어쓰기·밑줄·확장자)을 확인하세요. 이 폴더의 엑셀 파일:')
            for name in found:
                print(f"    {name}")
            return 2
        import pythoncom
        pythoncom.CoInitialize()
        try:
            result = process_file(Path(args.once), dry_run=args.dry_run, scm_dir=SCM_DIR,
                                  backup_dir=BACKUP_DIR, lock_file=SCM_LOCK_FILE)
        finally:
            pythoncom.CoUninitialize()
        return 0 if result.status == "success" else (3 if result.status == "busy" else 1)

    for d in (SCM_DIR, TRACKING_DIR):
        if not d.exists():
            print(f"폴더가 없습니다: {d}")
            return 2
    instance = FileLock(LOG_DIR / "SCM_Cargo_Tracking.instance.lock")
    if not instance.acquire(0):
        print('이미 실행 중인 Cargo Tracking 자동화가 있습니다. 이 창은 종료합니다.')
        return 4
    try:
        try:
            scm = locate_scm_file()
            scm_text = scm.name
        except Exception as exc:
            scm_text = f"(확인 필요) {exc}"
        log.info('감시 시작 | SCM=%s | 감시 폴더=%s', scm_text, TRACKING_DIR)
        print('SCM Cargo Tracking Automation v2 (신고 계획)')
        print(f"SCM 파일 : {scm_text}")
        print(f"감시 폴더: {TRACKING_DIR}")
        print('새 포워더 파일을 감시 폴더에 넣으면 자동 처리합니다. 종료: Ctrl+C\n')
        Watcher(TRACKING_DIR, StateStore(STATE_FILE)).run()
    finally:
        instance.release()
    return 0


if __name__ == "__main__":
    sys.exit(main())
