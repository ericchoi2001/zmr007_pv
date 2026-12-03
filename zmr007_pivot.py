# -*- coding: utf-8 -*-
"""ZMR007 입고내역 집계표 SAP 자동 추출 및 Excel 피벗테이블 생성 모듈."""

from __future__ import annotations

import gc
import json
import logging
import os
import re
import shutil
import subprocess
import tempfile
import time
from contextlib import contextmanager
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path
from typing import Iterable, Iterator
from urllib.parse import unquote

try:
    import pythoncom
    import win32com.client

    HAS_PYWIN32 = True
except ImportError:
    pythoncom = None
    win32com = None
    HAS_PYWIN32 = False


# ==================================================
# PATH / DEFAULT DETECTION
# ==================================================
SCRIPT_DIR = Path(__file__).resolve().parent
CONFIG_FILE_PATH = SCRIPT_DIR / "zmr007_config.json"

RELATIVE_ONEDRIVE_SUBPATH = Path(
    r"APAC EA Proc. & Sust_ - General"
    r"\DIRECT\05- Routine Calendar"
    r"\08. Closing Routine"
    r"\입고내역 집계표 (ZMR007)"
)


def default_previous_month(today: date | None = None) -> str:
    """기본 조회 종료월(전월 YYYY-MM)을 반환한다."""
    ref = today or date.today()
    if ref.month == 1:
        return f"{ref.year - 1}-12"
    return f"{ref.year}-{ref.month - 1:02d}"


def default_ytd_start_month(today: date | None = None) -> str:
    """기본 조회 시작월(전월이 속한 연도의 1월, YYYY-01)을 반환한다.

    2~12월 실행 시 올해 1월, 1월 실행 시(전월이 전년도 12월) 전년도 1월을 반환해
    시작월 > 종료월 역전을 방지한다.
    """
    ref = today or date.today()
    target_year = ref.year - 1 if ref.month == 1 else ref.year
    return f"{target_year}-01"


def default_current_month(today: date | None = None) -> str:
    """당월(YYYY-MM)을 반환한다."""
    ref = today or date.today()
    return f"{ref.year}-{ref.month:02d}"


def detect_saplogon_path() -> Path:
    """32비트/64비트 SAP GUI 설치 경로에서 saplogon.exe를 자동 탐색한다."""
    candidates = [
        Path(r"C:\Program Files (x86)\SAP\FrontEnd\SAPgui\saplogon.exe"),
        Path(r"C:\Program Files\SAP\FrontEnd\SAPGUI\saplogon.exe"),
        Path(r"C:\Program Files\SAP\FrontEnd\SAPgui\saplogon.exe"),
        Path(r"C:\Program Files (x86)\SAP\FrontEnd\SAPGUI\saplogon.exe"),
    ]
    for path in candidates:
        if path.is_file():
            return path
    return candidates[0]


def detect_default_output_path() -> Path:
    """현재 사용자의 OneDrive 경로를 자동 탐색하고, 없으면 문서 폴더를 반환한다."""
    onedrive_roots: list[Path] = []
    for env_key in ("OneDriveCommercial", "OneDrive"):
        raw = os.environ.get(env_key, "").strip()
        if raw:
            onedrive_roots.append(Path(raw))

    home = Path.home()
    onedrive_roots.append(home / "OneDrive - Anheuser-Busch InBev")

    # 1) 기존 팀 공유 폴더 경로가 이미 존재하는 경우 우선 선택
    for root in onedrive_roots:
        candidate = root / RELATIVE_ONEDRIVE_SUBPATH
        if candidate.exists():
            return candidate

    # 2) OneDrive 루트가 존재하면 하위 경로 제안
    for root in onedrive_roots:
        if root.exists():
            return root / RELATIVE_ONEDRIVE_SUBPATH

    # 3) OneDrive 미사용 PC용 안전 기본값
    return home / "Documents" / "ZMR007"


# ==================================================
# CONFIG
# ==================================================
PERIOD_PATTERN = re.compile(r"^\d{4}-\d{2}$")


@dataclass(frozen=True)
class Config:
    saplogon_path: Path = field(default_factory=detect_saplogon_path)
    sap_system_name: str = "ERP Production System [PRD]"
    tcode: str = "ZMR007"
    plant_low: str = "1000"
    plant_high: str = "9000"
    period_low: str = field(default_factory=default_ytd_start_month)
    period_high: str = field(default_factory=default_previous_month)
    material_types: tuple[str, ...] = ("VERP", "ROH", "ZSTR", "HALB", "ZEMP")
    base_output_path: Path = field(default_factory=detect_default_output_path)

    # Timeout settings (seconds)
    sap_close_timeout: int = 20
    sap_login_timeout: int = 90
    sap_query_timeout: int = 120
    export_file_timeout: int = 180
    excel_auto_open_timeout: int = 30
    file_unlock_timeout: int = 60

    @property
    def export_filename(self) -> str:
        low = self.period_low.replace("-", "")
        high = self.period_high.replace("-", "")
        return f"입고내역집계표({low} {high}).xlsx"

    @property
    def export_file_path(self) -> Path:
        return self.base_output_path / self.export_filename

    @property
    def period_high_month(self) -> int | None:
        match = re.search(r"(\d{4})[-./]?(\d{2})$", self.period_high.strip())
        if not match:
            return None
        month = int(match.group(2))
        return month if 1 <= month <= 12 else None

    def to_dict(self) -> dict:
        # 조회 기간은 매월 실행 시점 기준(1월~전월)으로 자동 계산되도록 영구 저장에서 제외
        return {
            "saplogon_path": str(self.saplogon_path),
            "sap_system_name": self.sap_system_name,
            "tcode": self.tcode,
            "plant_low": self.plant_low,
            "plant_high": self.plant_high,
            "material_types": list(self.material_types),
            "base_output_path": str(self.base_output_path),
        }

    @classmethod
    def from_dict(cls, data: dict) -> Config:
        defaults = cls()
        raw_materials = data.get("material_types", defaults.material_types)
        if isinstance(raw_materials, str):
            materials = tuple(
                item.strip() for item in raw_materials.split(",") if item.strip()
            )
        else:
            materials = tuple(
                str(item).strip() for item in raw_materials if str(item).strip()
            )

        sap_path = Path(data.get("saplogon_path") or defaults.saplogon_path)
        if not sap_path.is_file():
            detected_sap = detect_saplogon_path()
            if detected_sap.is_file():
                sap_path = detected_sap

        return cls(
            saplogon_path=sap_path,
            sap_system_name=str(
                data.get("sap_system_name") or defaults.sap_system_name
            ).strip(),
            tcode=str(data.get("tcode") or defaults.tcode).strip(),
            plant_low=str(data.get("plant_low") or defaults.plant_low).strip(),
            plant_high=str(data.get("plant_high") or defaults.plant_high).strip(),
            period_low=defaults.period_low,
            period_high=defaults.period_high,
            material_types=materials or defaults.material_types,
            base_output_path=Path(
                data.get("base_output_path") or defaults.base_output_path
            ),
        )


def load_config(config_path: Path = CONFIG_FILE_PATH) -> Config:
    """저장된 JSON 설정을 불러오며, 없으면 현재 PC 환경 기준 기본값을 반환한다."""
    if config_path.is_file():
        try:
            data = json.loads(config_path.read_text(encoding="utf-8"))
            if isinstance(data, dict):
                return Config.from_dict(data)
        except Exception as err:
            logger.warning("설정 파일 읽기 실패(기본값 사용): %s", err)
    return Config()


def save_config(config: Config, config_path: Path = CONFIG_FILE_PATH) -> None:
    """현재 설정을 JSON 파일로 저장한다."""
    config_path.parent.mkdir(parents=True, exist_ok=True)
    config_path.write_text(
        json.dumps(config.to_dict(), ensure_ascii=False, indent=2),
        encoding="utf-8",
    )


def validate_config(config: Config) -> list[str]:
    """실행 전 입력값 및 PC 환경을 점검해 오류 목록을 반환한다."""
    errors: list[str] = []

    if not HAS_PYWIN32:
        errors.append(
            "pywin32 패키지가 설치되어 있지 않습니다. "
            "터미널에서 'pip install pywin32'를 실행한 뒤 다시 시도하세요."
        )

    if not PERIOD_PATTERN.fullmatch(config.period_low):
        errors.append(f"조회 시작월 형식이 올바르지 않습니다 (YYYY-MM): {config.period_low}")
    if not PERIOD_PATTERN.fullmatch(config.period_high):
        errors.append(f"조회 종료월 형식이 올바르지 않습니다 (YYYY-MM): {config.period_high}")

    if (
        PERIOD_PATTERN.fullmatch(config.period_low)
        and PERIOD_PATTERN.fullmatch(config.period_high)
    ):
        low_month = int(config.period_low.split("-")[1])
        high_month = int(config.period_high.split("-")[1])
        if not (1 <= low_month <= 12) or not (1 <= high_month <= 12):
            errors.append("조회 월은 01~12 사이여야 합니다.")
        elif config.period_low > config.period_high:
            errors.append("조회 시작월이 종료월보다 클 수 없습니다.")

    if not config.plant_low or not config.plant_high:
        errors.append("플랜트(LOW / HIGH)를 입력하세요.")

    if not str(config.base_output_path).strip():
        errors.append("저장 폴더 경로를 지정하세요.")

    target_exists = (
        config.export_file_path.is_file() and config.export_file_path.stat().st_size > 0
    )
    if not target_exists:
        if not config.saplogon_path.is_file():
            errors.append(
                f"SAP Logon 실행 파일을 찾을 수 없습니다: {config.saplogon_path}"
            )
        if not config.sap_system_name:
            errors.append("SAP 시스템명을 입력하세요.")
        if not config.tcode:
            errors.append("T-Code를 입력하세요.")

    return errors


# ==================================================
# CONSTANTS & LOGGING
# ==================================================
XL_TO_LEFT = -4159
XL_UP = -4162
XL_DATABASE = 1
XL_ROW_FIELD = 1
XL_COLUMN_FIELD = 2
XL_PAGE_FIELD = 3
XL_SUM = -4157
XL_TABULAR_ROW = 1
XL_REPEAT_LABELS = 2
XL_CALCULATION_AUTOMATIC = -4105
XL_CALCULATION_MANUAL = -4135

# Excel COM 일시적 참조 끊김 / 서버 바쁨 오류 코드
# 0x800a01a8 (Object required), RPC_E_CALL_REJECTED, RPC_E_SERVERCALL_RETRYLATER
TRANSIENT_COM_HRESULTS = {-2146827864, -2147418111, -2147417846}

PIVOT_SHEET_PATTERN = re.compile(r"^pv(_\d{2})?$", re.IGNORECASE)

logger = logging.getLogger("zmr007")
if not logger.handlers:
    _console_handler = logging.StreamHandler()
    _console_handler.setFormatter(
        logging.Formatter("[%(asctime)s] %(levelname)s - %(message)s", "%H:%M:%S")
    )
    logger.addHandler(_console_handler)
    logger.setLevel(logging.INFO)


def _ensure_pywin32() -> None:
    if not HAS_PYWIN32:
        raise RuntimeError(
            "pywin32 패키지가 설치되어 있지 않습니다. "
            "'pip install pywin32' 설치 후 다시 실행하세요."
        )


# ==================================================
# SAP SESSION / CONNECTION
# ==================================================
_NO_WINDOW = getattr(subprocess, "CREATE_NO_WINDOW", 0)


def _is_process_running(image_name: str) -> bool:
    try:
        result = subprocess.run(
            ["tasklist", "/FI", f"IMAGENAME eq {image_name}", "/NH"],
            stdin=subprocess.DEVNULL,
            stdout=subprocess.PIPE,
            stderr=subprocess.DEVNULL,
            creationflags=_NO_WINDOW,
            timeout=10,
            check=False,
        )
        raw_stdout = result.stdout or b""
        return image_name.lower().encode("ascii", errors="ignore") in raw_stdout.lower()
    except Exception:
        return False


def close_existing_sap_sessions(timeout: int = 20) -> None:
    """기존 SAP GUI 세션을 정상 종료 시도 후, 잔여 프로세스를 강제 종료한다."""
    _ensure_pywin32()
    logger.info("기존 SAP 세션 정리 시작")

    try:
        sap_gui_auto = win32com.client.GetObject("SAPGUI")
        application = sap_gui_auto.GetScriptingEngine

        for conn_idx in range(application.Children.Count - 1, -1, -1):
            try:
                connection = application.Children(conn_idx)
                for sess_idx in range(connection.Children.Count - 1, -1, -1):
                    try:
                        session = connection.Children(sess_idx)
                        session.findById("wnd[0]").close()
                        time.sleep(0.3)
                        # 로그오프 확인 팝업의 '예(OPTION1)'만 클릭
                        try:
                            session.findById("wnd[1]/usr/btnSPOP-OPTION1").press()
                        except Exception:
                            pass
                    except Exception:
                        pass
            except Exception:
                pass
    except Exception:
        # 실행 중인 SAP GUI가 없거나 스크립팅 엔진 미활성 상태
        pass

    deadline = time.time() + timeout
    while time.time() < deadline:
        try:
            application = win32com.client.GetObject("SAPGUI").GetScriptingEngine
            if application.Children.Count == 0:
                break
        except Exception:
            break
        time.sleep(0.5)

    # 충돌 방지를 위해 잔여 saplogon.exe 프로세스 강제 종료
    subprocess.run(
        ["taskkill", "/F", "/IM", "saplogon.exe"],
        stdin=subprocess.DEVNULL,
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
        creationflags=_NO_WINDOW,
        check=False,
    )

    kill_deadline = time.time() + 10
    while time.time() < kill_deadline and _is_process_running("saplogon.exe"):
        time.sleep(0.5)

    time.sleep(1.0)
    logger.info("기존 SAP 세션 정리 완료")


def connect_sap(config: Config):
    """SAP Logon을 새로 실행하고 대상 시스템에 연결된 세션을 반환한다."""
    _ensure_pywin32()
    if not config.saplogon_path.is_file():
        raise FileNotFoundError(
            f"SAP Logon 실행 파일을 찾을 수 없습니다: {config.saplogon_path}"
        )

    close_existing_sap_sessions(timeout=config.sap_close_timeout)

    logger.info("SAP Logon 실행: %s", config.saplogon_path)
    subprocess.Popen([str(config.saplogon_path)])

    application = None
    for _ in range(30):
        try:
            application = win32com.client.GetObject("SAPGUI").GetScriptingEngine
            break
        except Exception:
            time.sleep(1)

    if application is None:
        raise RuntimeError(
            "SAP GUI Scripting Engine 연결 실패. "
            "SAP GUI 옵션에서 '스크립팅 사용'이 켜져 있는지 확인하세요."
        )

    connection = application.OpenConnection(config.sap_system_name, True)
    logger.info("SAP 로그인 대기: %s", config.sap_system_name)

    deadline = time.time() + config.sap_login_timeout
    while time.time() < deadline:
        try:
            if connection.Children.Count > 0:
                session = connection.Children(connection.Children.Count - 1)
                session.findById("wnd[0]")
                if not session.Busy:
                    logger.info("SAP 연결 완료")
                    return session
        except Exception:
            pass
        time.sleep(1)

    raise RuntimeError("SAP Session 생성 실패 (로그인 타임아웃)")


def wait_for_sap_control(
    session,
    control_id: str,
    timeout: int = 30,
    check_error_bar: bool = False,
):
    """SAP 세션이 유휴 상태가 되고 지정 컨트롤이 나타날 때까지 대기한다."""
    deadline = time.time() + timeout
    last_error: Exception | None = None

    while time.time() < deadline:
        try:
            if not session.Busy:
                try:
                    return session.findById(control_id)
                except Exception as err:
                    last_error = err
                    if check_error_bar:
                        _raise_if_sap_error_bar(session)
        except RuntimeError:
            raise
        except Exception as err:
            last_error = err
        time.sleep(0.5)

    try:
        screen_title = session.findById("wnd[0]").Text
    except Exception:
        screen_title = "Unknown"

    raise RuntimeError(
        f"SAP 컨트롤을 찾지 못했습니다: {control_id}\n"
        f"현재 화면: {screen_title}\n"
        f"마지막 오류: {last_error}"
    )


def _raise_if_sap_error_bar(session) -> None:
    """상태 표시줄에 치명적 오류(E/A) 메시지가 있으면 즉시 예외를 발생시킨다."""
    try:
        sbar = session.findById("wnd[0]/sbar")
        if sbar.MessageType in ("E", "A") and str(sbar.Text).strip():
            raise RuntimeError(f"SAP 조회 오류 ({sbar.MessageType}): {sbar.Text}")
    except RuntimeError:
        raise
    except Exception:
        pass


# ==================================================
# SAP ZMR007 DOWNLOAD
# ==================================================
def _fill_material_types(session, material_types: Iterable[str]) -> None:
    items = [m.strip() for m in material_types if str(m).strip()]
    if not items:
        return

    session.findById("wnd[0]/usr/btn%_S_MTART_%_APP_%-VALU_PUSH").press()
    wait_for_sap_control(session, "wnd[1]/tbar[0]/btn[8]", timeout=15)

    table_id = (
        "wnd[1]/usr/tabsTAB_STRIP/tabpSIVA/"
        "ssubSCREEN_HEADER:SAPLALDB:3010/"
        "tblSAPLALDBSINGLE"
    )
    table = session.findById(table_id)
    visible_rows = max(int(getattr(table, "VisibleRowCount", 7) or 7), 1)

    for idx, material_type in enumerate(items):
        if idx < visible_rows:
            row_idx = idx
        else:
            table.verticalScrollbar.position = idx - visible_rows + 1
            table = session.findById(table_id)
            row_idx = visible_rows - 1

        session.findById(
            f"{table_id}/ctxtRSCSEL_255-SLOW_I[1,{row_idx}]"
        ).text = material_type

    session.findById("wnd[1]/tbar[0]/btn[8]").press()


def _wait_for_sap_save_dialog(session, timeout: int = 30) -> None:
    """스프레드시트 형식 선택 팝업이 중간에 뜨면 자동 확인 후 저장 경로 창을 대기한다."""
    deadline = time.time() + timeout
    confirmed_format_popup = False

    while time.time() < deadline:
        try:
            if not session.Busy:
                try:
                    session.findById("wnd[1]/usr/ctxtDY_PATH")
                    return
                except Exception:
                    pass

                # '항상 선택한 형식 사용'이 해제된 PC에서 뜨는 스프레드시트 선택 창 처리
                if not confirmed_format_popup:
                    for format_ctrl in (
                        "wnd[1]/usr/cmbG_LISTBOX",
                        "wnd[1]/usr/radRB_OTHERS",
                    ):
                        try:
                            session.findById(format_ctrl)
                            session.findById("wnd[1]/tbar[0]/btn[0]").press()
                            confirmed_format_popup = True
                            logger.info("스프레드시트 형식 선택 팝업 자동 확인")
                            break
                        except Exception:
                            pass
        except Exception:
            pass
        time.sleep(0.5)

    raise RuntimeError("SAP 파일 저장 경로 대화상자(DY_PATH)를 찾지 못했습니다.")


def download_zmr007(session, config: Config) -> None:
    """ZMR007을 조회하고 ALV 결과를 지정 경로의 Excel 파일로 내보낸다."""
    session.findById("wnd[0]").maximize()
    session.findById("wnd[0]/tbar[0]/okcd").text = f"/N{config.tcode}"
    session.findById("wnd[0]").sendVKey(0)

    wait_for_sap_control(session, "wnd[0]/usr/ctxtP_WERKS-LOW", timeout=30)

    session.findById("wnd[0]/usr/ctxtP_WERKS-LOW").text = config.plant_low
    session.findById("wnd[0]/usr/ctxtP_WERKS-HIGH").text = config.plant_high
    session.findById("wnd[0]/usr/ctxtS_PSPMON-LOW").text = config.period_low
    session.findById("wnd[0]/usr/ctxtS_PSPMON-HIGH").text = config.period_high
    _fill_material_types(session, config.material_types)

    session.findById("wnd[0]").sendVKey(8)
    logger.info("ZMR007 조회 실행")

    alv = wait_for_sap_control(
        session,
        "wnd[0]/usr/cntlCON/shellcont/shell",
        timeout=config.sap_query_timeout,
        check_error_bar=True,
    )
    alv.pressToolbarContextButton("&MB_EXPORT")
    time.sleep(0.5)
    alv.selectContextMenuItem("&XXL")

    _wait_for_sap_save_dialog(session, timeout=30)
    config.base_output_path.mkdir(parents=True, exist_ok=True)
    session.findById("wnd[1]/usr/ctxtDY_PATH").text = str(config.base_output_path)
    session.findById("wnd[1]/usr/ctxtDY_FILENAME").text = config.export_filename
    session.findById("wnd[1]/tbar[0]/btn[0]").press()
    logger.info("SAP 파일 저장 요청 완료: %s", config.export_file_path)


# ==================================================
# SAP AUTO-OPENED EXCEL CLOSE & FILE READY WAIT
# ==================================================
def _matches_target_workbook(
    candidate_path: str, target_name: str, target_path: str
) -> bool:
    if not candidate_path:
        return False
    decoded = unquote(candidate_path)
    norm_full = os.path.normcase(decoded)
    basename = decoded.replace("\\", "/").rsplit("/", 1)[-1].lower()
    return norm_full == target_path or basename == target_name


def _close_workbook_safely(wb) -> bool:
    """대상 통합문서를 팝업 없이 닫고, 빈 Excel 인스턴스라면 종료한다."""
    excel_app = wb.Application
    prev_alerts = None
    try:
        prev_alerts = excel_app.DisplayAlerts
        excel_app.DisplayAlerts = False
        wb_name = wb.Name
        wb.Close(SaveChanges=False)
        logger.info("SAP 자동 실행 통합문서 닫기 완료: %s", wb_name)
    finally:
        if prev_alerts is not None:
            try:
                excel_app.DisplayAlerts = prev_alerts
            except Exception:
                pass

    try:
        if excel_app.Workbooks.Count == 0:
            excel_app.Quit()
            logger.info("빈 Excel 인스턴스 종료 완료")
    except Exception:
        pass
    return True


def close_open_workbook_anywhere(target_file: Path) -> bool:
    """실행 중인 모든 Excel 인스턴스(ROT 포함)에서 대상 통합문서를 찾아 닫는다."""
    _ensure_pywin32()
    target_name = target_file.name.lower()
    target_path = os.path.normcase(str(target_file.resolve()))
    closed = False

    # 1) Windows ROT 전체 탐색 (여러 Excel 인스턴스 + OneDrive URL 대응)
    try:
        rot = pythoncom.GetRunningObjectTable()
        ctx = pythoncom.CreateBindCtx(0)
        for moniker in rot.EnumRunning():
            try:
                display_name = moniker.GetDisplayName(ctx, None)
            except Exception:
                continue

            if not _matches_target_workbook(display_name, target_name, target_path):
                continue

            try:
                raw_obj = rot.GetObject(moniker)
                wb = win32com.client.Dispatch(
                    raw_obj.QueryInterface(pythoncom.IID_IDispatch)
                )
                if _close_workbook_safely(wb):
                    closed = True
            except Exception:
                pass
    except Exception:
        pass

    if closed:
        return True

    # 2) Fallback: 기본 활성 Excel 인스턴스 탐색
    try:
        excel_app = win32com.client.GetActiveObject("Excel.Application")
        for idx in range(excel_app.Workbooks.Count, 0, -1):
            wb = excel_app.Workbooks(idx)
            wb_name = str(wb.Name)
            try:
                wb_full = str(wb.FullName)
            except Exception:
                wb_full = ""

            if _matches_target_workbook(
                wb_name, target_name, target_path
            ) or _matches_target_workbook(wb_full, target_name, target_path):
                return _close_workbook_safely(wb)
    except Exception:
        pass

    return False


def _is_file_unlocked(path: Path) -> bool:
    try:
        with open(path, "r+b"):
            return True
    except OSError:
        return False


def wait_for_export_and_close_excel(config: Config) -> None:
    """SAP 출력 파일 생성 완료, 자동 실행된 Excel 종료, 파일 잠금 해제를 순차 보장한다."""
    target_file = config.export_file_path
    closed_sap_excel = False

    # 1) 파일 생성 및 크기 안정화 대기 (도중에 Excel이 먼저 열리면 즉시 닫음)
    logger.info("SAP 출력 파일 생성 완료 대기")
    deadline = time.time() + config.export_file_timeout
    prev_size = -1
    stable_ticks = 0

    while time.time() < deadline:
        if not closed_sap_excel and close_open_workbook_anywhere(target_file):
            closed_sap_excel = True

        if target_file.is_file():
            try:
                curr_size = target_file.stat().st_size
                if curr_size > 0 and curr_size == prev_size:
                    stable_ticks += 1
                else:
                    stable_ticks = 0
                prev_size = curr_size

                if stable_ticks >= 2:
                    logger.info("파일 생성 완료 확인 (%d bytes)", curr_size)
                    break
            except OSError:
                pass
        time.sleep(0.5)
    else:
        raise TimeoutError(f"SAP 출력 파일 생성 타임아웃: {target_file}")

    # 2) 파일 생성 직후 SAP가 Excel을 자동 실행하는 경우를 포착해 닫기
    if not closed_sap_excel:
        logger.info(
            "SAP 자동 실행 Excel 감지 및 닫기 대기 (최대 %d초)",
            config.excel_auto_open_timeout,
        )
        excel_deadline = time.time() + config.excel_auto_open_timeout
        while time.time() < excel_deadline:
            if close_open_workbook_anywhere(target_file):
                closed_sap_excel = True
                break
            time.sleep(0.5)

        if not closed_sap_excel:
            logger.info("자동 실행된 Excel이 감지되지 않았습니다. 파일 잠금 확인으로 진행합니다.")

    # 3) Excel 종료 및 OneDrive 동기화 직후의 OS 파일 잠금 해제 대기
    logger.info("파일 잠금 해제 확인 중")
    unlock_deadline = time.time() + config.file_unlock_timeout
    while time.time() < unlock_deadline:
        close_open_workbook_anywhere(target_file)
        if _is_file_unlocked(target_file):
            logger.info("파일 잠금 해제 확인 완료")
            return
        time.sleep(1.0)

    raise TimeoutError(f"파일 잠금 해제 타임아웃: {target_file}")


# ==================================================
# EXCEL HIDDEN PROCESSING / PIVOT BUILDER
# ==================================================
@contextmanager
def _hidden_excel_session(file_path: Path) -> Iterator[tuple]:
    """격리된 숨김 Excel 인스턴스로 통합문서를 열고, 종료 시 안전하게 정리한다."""
    _ensure_pywin32()
    pythoncom.CoInitialize()
    excel = None
    wb = None
    try:
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        excel.ScreenUpdating = False
        excel.EnableEvents = False
        excel.AskToUpdateLinks = False

        try:
            wb = excel.Workbooks.Open(
                str(file_path),
                UpdateLinks=0,
                ReadOnly=False,
                IgnoreReadOnlyRecommended=True,
                AddToMru=False,
            )
            if wb.ReadOnly:
                raise PermissionError("파일이 읽기 전용으로 열렸습니다.")
            try:
                wb.AutoSaveOn = False
            except Exception:
                pass
        except Exception as err:
            raise RuntimeError(
                "Excel 파일을 편집 모드로 열 수 없습니다. "
                f"파일이 다른 곳에서 열려 있다면 닫고 다시 실행하세요.\n파일: {file_path}"
            ) from err

        yield excel, wb
    finally:
        # 정상 완료 시 본문에서 wb.Save()를 호출하므로, 예외 종료 시 덮어쓰기 방지(SaveChanges=False)
        if wb is not None:
            try:
                wb.Close(SaveChanges=False)
            except Exception:
                pass
            wb = None

        if excel is not None:
            try:
                excel.Quit()
            except Exception:
                pass
            excel = None

        gc.collect()
        pythoncom.CoUninitialize()
        time.sleep(1.0)


def _flag_com_methods(obj, *method_names: str) -> None:
    """Late-bound win32com(dynamic)에서 메서드를 프로퍼티로 오판하는 OLE 0x800a01a8 오류를 방지한다."""
    flag_fn = getattr(obj, "_FlagAsMethod", None)
    if callable(flag_fn):
        for name in method_names:
            try:
                flag_fn(name)
            except Exception:
                pass


def _is_transient_com_error(err: Exception) -> bool:
    hresult = getattr(err, "hresult", None)
    if hresult in TRANSIENT_COM_HRESULTS:
        return True
    args = getattr(err, "args", None)
    if args and args[0] in TRANSIENT_COM_HRESULTS:
        return True
    return False


def _col_letter(col_num: int) -> str:
    result = ""
    while col_num:
        col_num, remainder = divmod(col_num - 1, 26)
        result = chr(65 + remainder) + result
    return result


def _normalize_name(value: object) -> str:
    return "".join(str(value).split()).lower()


def _get_pivot_field(
    pivot,
    header_names: dict[str, str],
    *candidate_names: str,
):
    """헤더 매핑을 우선 사용해 1회 COM 호출로 PivotField를 찾고, 실패 시 전체 순회로 보완한다."""
    for cand in candidate_names:
        exact_name = header_names.get(_normalize_name(cand))
        if exact_name:
            try:
                return pivot.PivotFields(exact_name)
            except Exception:
                pass
        try:
            return pivot.PivotFields(cand)
        except Exception:
            pass

    wanted = {_normalize_name(name) for name in candidate_names}
    fields = pivot.PivotFields()
    for idx in range(1, fields.Count + 1):
        field_obj = fields.Item(idx)
        if _normalize_name(field_obj.Name) in wanted:
            return field_obj
    raise RuntimeError(f"피벗 필드를 찾을 수 없습니다: {candidate_names}")


def _apply_page_filter_items(field_obj, item_names: tuple[str, ...]) -> None:
    """이미 PAGE_FIELD로 배치된 필드에 자재 유형 필터를 안전하게 적용한다."""
    _flag_com_methods(field_obj, "ClearAllFilters")
    field_obj.ClearAllFilters()

    targets = [str(name).strip().upper() for name in item_names if str(name).strip()]
    if not targets:
        return

    pivot_items = field_obj.PivotItems()
    available: dict[str, str] = {}
    for idx in range(1, pivot_items.Count + 1):
        actual_name = str(pivot_items.Item(idx).Name)
        available[actual_name.strip().upper()] = actual_name

    matched = [available[t] for t in targets if t in available]
    if not matched:
        logger.warning(
            "필터 항목 없음 - %s: %s (전체 항목 유지)", field_obj.Name, item_names
        )
        return

    matched_set = set(matched)
    # 데이터에 존재하는 모든 항목이 이미 선택 대상이면 불필요한 다중 토글 COM 호출 생략
    if matched_set == set(available.values()):
        return

    if len(matched) == 1:
        field_obj.CurrentPage = matched[0]
        return

    field_obj.EnableMultiplePageItems = True
    for idx in range(1, pivot_items.Count + 1):
        item = pivot_items.Item(idx)
        if str(item.Name) in matched_set:
            try:
                item.Visible = True
            except Exception:
                pass
    for idx in range(1, pivot_items.Count + 1):
        item = pivot_items.Item(idx)
        if str(item.Name) not in matched_set:
            try:
                item.Visible = False
            except Exception:
                pass


def _apply_latest_month_filter(month_field, latest_month: int) -> None:
    """이미 COLUMN_FIELD로 배치된 월 필드에서 최종 월만 표시한다."""
    _flag_com_methods(month_field, "ClearAllFilters")
    month_field.ClearAllFilters()

    target = str(int(latest_month))
    target_variants = {target, f"{target}.0", f"{int(latest_month):02d}"}

    pivot_items = month_field.PivotItems()
    matching_item = None
    for idx in range(1, pivot_items.Count + 1):
        item = pivot_items.Item(idx)
        if str(item.Name).strip() in target_variants:
            matching_item = item
            break

    if matching_item is None:
        raise RuntimeError(f"최종 월({latest_month}) 항목을 피벗에서 찾을 수 없습니다.")

    matching_item.Visible = True
    for idx in range(1, pivot_items.Count + 1):
        item = pivot_items.Item(idx)
        if item.Name != matching_item.Name:
            try:
                item.Visible = False
            except Exception:
                pass


def _configure_pivot_layout(pivot, repeat_labels: bool = True, row_grand: bool = True) -> None:
    pivot.RowAxisLayout(XL_TABULAR_ROW)
    if repeat_labels:
        pivot.RepeatAllLabels(XL_REPEAT_LABELS)
    pivot.RowGrand = row_grand
    pivot.ColumnGrand = True
    pivot.TableStyle2 = "PivotStyleLight16"
    pivot.ShowTableStyleRowHeaders = True
    pivot.ShowTableStyleColumnHeaders = True
    pivot.ShowTableStyleRowStripes = False
    pivot.ShowTableStyleColumnStripes = False

    row_fields = pivot.RowFields
    for idx in range(1, row_fields.Count + 1):
        row_fields.Item(idx).Subtotals = (False,) * 12


def _locate_raw_sheet(wb):
    for idx in range(1, wb.Worksheets.Count + 1):
        ws = wb.Worksheets(idx)
        if str(ws.Name).strip().lower() == "raw":
            return ws
    raw_ws = wb.Worksheets(1)
    raw_ws.Name = "raw"
    return raw_ws


def _detect_header(raw_ws) -> tuple[int, dict[str, int], dict[str, str]]:
    """헤더 행, 정규화명->컬럼번호, 정규화명->원본헤더명 매핑을 단일 Range 조회로 추출한다."""
    required = {_normalize_name("송장확인금액"), _normalize_name("월")}
    for candidate_row in (2, 1):
        last_col = raw_ws.Cells(candidate_row, raw_ws.Columns.Count).End(XL_TO_LEFT).Column
        if last_col < 1:
            continue
        raw_vals = raw_ws.Range(
            raw_ws.Cells(candidate_row, 1),
            raw_ws.Cells(candidate_row, last_col),
        ).Value2
        if isinstance(raw_vals, tuple):
            row_cells = raw_vals[0] if isinstance(raw_vals[0], tuple) else raw_vals
        else:
            row_cells = (raw_vals,)

        header_map: dict[str, int] = {}
        header_names: dict[str, str] = {}
        for col, val in enumerate(row_cells, 1):
            if val is not None and str(val).strip():
                norm = _normalize_name(val)
                header_map[norm] = col
                header_names[norm] = str(val)
        if required.issubset(header_map):
            return candidate_row, header_map, header_names
    raise RuntimeError("RAW 시트에서 필수 헤더('송장확인금액', '월')를 찾을 수 없습니다.")


def _read_column_values(ws, start_row: int, end_row: int, col: int) -> list:
    raw = ws.Range(ws.Cells(start_row, col), ws.Cells(end_row, col)).Value2
    if not isinstance(raw, tuple):
        return [raw]
    return [row[0] if isinstance(row, tuple) else row for row in raw]


def _determine_latest_month(
    raw_ws,
    header_map: dict[str, int],
    data_start_row: int,
    last_row: int,
    month_col: int,
    config: Config,
) -> int:
    months_raw = _read_column_values(raw_ws, data_start_row, last_row, month_col)

    year_col = None
    for year_key in ("연도", "회계연도", "년"):
        if _normalize_name(year_key) in header_map:
            year_col = header_map[_normalize_name(year_key)]
            break

    if year_col is not None:
        years_raw = _read_column_values(raw_ws, data_start_row, last_row, year_col)
        valid_ym: list[tuple[int, int]] = []
        for y_val, m_val in zip(years_raw, months_raw):
            try:
                y_int = int(float(y_val))
                m_int = int(float(m_val))
                if 1 <= m_int <= 12:
                    valid_ym.append((y_int, m_int))
            except (TypeError, ValueError):
                continue
        if valid_ym:
            return max(valid_ym)[1]

    valid_months: list[int] = []
    for m_val in months_raw:
        try:
            m_int = int(float(m_val))
            if 1 <= m_int <= 12:
                valid_months.append(m_int)
        except (TypeError, ValueError):
            continue

    if not valid_months:
        raise RuntimeError("RAW 데이터에서 유효한 월(1~12)을 찾을 수 없습니다.")

    if config.period_high_month in valid_months:
        return config.period_high_month

    return max(valid_months)


def _cleanup_old_sheets(wb, protected_names: set[str]) -> None:
    """기존 피벗 시트(pv, pv_XX) 및 완전 빈 시트를 정리한다."""
    for idx in range(wb.Worksheets.Count, 0, -1):
        ws = wb.Worksheets(idx)
        name_lower = str(ws.Name).strip().lower()
        if name_lower in protected_names:
            continue

        if PIVOT_SHEET_PATTERN.fullmatch(name_lower):
            ws.Delete()
            continue

        try:
            used = ws.UsedRange
            is_blank = used.Cells.Count == 1 and used.Cells(1, 1).Value in (None, "")
            if is_blank:
                ws.Delete()
        except Exception:
            pass


def _copy_file_with_retry(src: Path, dst: Path, timeout: int = 20) -> None:
    """OneDrive 동기화 잠금에 대비해 재시도하며 완성 파일을 원본 경로로 복사한다."""
    deadline = time.time() + timeout
    last_error: Exception | None = None
    while time.time() < deadline:
        try:
            shutil.copy2(src, dst)
            return
        except OSError as err:
            last_error = err
            time.sleep(1.0)
    raise RuntimeError(
        f"완성된 파일을 저장 경로에 덮어쓸 수 없습니다(파일이 열려 있거나 동기화 잠금 중): {dst}\n"
        f"원인: {last_error}"
    )


def _create_pivots_in_workbook(work_file: Path, config: Config) -> str:
    """로컬 작업 파일에서 RAW 정리 및 메인/최종월 피벗테이블을 생성해 저장한다."""
    with _hidden_excel_session(work_file) as (excel, wb):
        try:
            excel.Calculation = XL_CALCULATION_MANUAL
        except Exception:
            pass

        raw_ws = _locate_raw_sheet(wb)
        header_row, header_map, header_names = _detect_header(raw_ws)

        amount_col = header_map[_normalize_name("송장확인금액")]
        month_col = header_map[_normalize_name("월")]

        if header_row == 1:
            raw_ws.Rows(1).Insert()
            header_row = 2

        data_start_row = header_row + 1
        last_col = raw_ws.Cells(header_row, raw_ws.Columns.Count).End(XL_TO_LEFT).Column
        last_row = raw_ws.Cells(raw_ws.Rows.Count, month_col).End(XL_UP).Row

        if last_row < data_start_row:
            raise RuntimeError("RAW 시트에 처리할 데이터가 없습니다.")

        amount_col_letter = _col_letter(amount_col)
        if amount_col > 1:
            raw_ws.Cells(1, amount_col - 1).Value = "합계"
        raw_ws.Cells(1, amount_col).Formula = (
            f"=SUBTOTAL(9,{amount_col_letter}{data_start_row}:{amount_col_letter}{last_row})"
        )
        raw_ws.Cells(1, amount_col).NumberFormat = "#,##0"

        latest_month = _determine_latest_month(
            raw_ws, header_map, data_start_row, last_row, month_col, config
        )
        latest_sheet_name = f"pv_{latest_month:02d}"

        _cleanup_old_sheets(wb, protected_names={"raw"})

        last_col_letter = _col_letter(last_col)
        escaped_raw = str(raw_ws.Name).replace("'", "''")
        source_data = f"'{escaped_raw}'!$A${header_row}:${last_col_letter}${last_row}"
        cache = wb.PivotCaches().Create(SourceType=XL_DATABASE, SourceData=source_data)

        # 1) 메인 피벗 시트 ('pv') - ManualUpdate로 일괄 배치 후 단일 갱신
        pv_ws = wb.Worksheets.Add(Before=raw_ws)
        pv_ws.Name = "pv"
        main_pivot = cache.CreatePivotTable(
            TableDestination=pv_ws.Range("A5"), TableName="PV_MAIN"
        )
        _flag_com_methods(
            main_pivot,
            "AddDataField",
            "RowAxisLayout",
            "RepeatAllLabels",
            "RefreshTable",
        )
        main_pivot.ManualUpdate = True

        _get_pivot_field(main_pivot, header_names, "자재 유형", "자재유형").Orientation = XL_PAGE_FIELD
        _get_pivot_field(main_pivot, header_names, "자재 그룹").Orientation = XL_PAGE_FIELD
        _get_pivot_field(main_pivot, header_names, "자재 그룹 내역").Orientation = XL_PAGE_FIELD

        month_field = _get_pivot_field(main_pivot, header_names, "월")
        month_field.Orientation = XL_COLUMN_FIELD
        month_field.Position = 1

        for pos, names in enumerate((("자재",), ("내역",)), 1):
            field_obj = _get_pivot_field(main_pivot, header_names, *names)
            field_obj.Orientation = XL_ROW_FIELD
            field_obj.Position = pos

        main_pivot.AddDataField(
            _get_pivot_field(main_pivot, header_names, "송장확인수량"),
            "합계 : 송장확인수량",
            XL_SUM,
        )
        main_pivot.ManualUpdate = False

        # ManualUpdate 커밋 후 최신 PivotTable 참조 재획득
        main_pivot = pv_ws.PivotTables("PV_MAIN")
        _flag_com_methods(
            main_pivot, "RowAxisLayout", "RepeatAllLabels", "RefreshTable"
        )
        _configure_pivot_layout(main_pivot, repeat_labels=True, row_grand=False)
        _apply_page_filter_items(
            _get_pivot_field(main_pivot, header_names, "자재 유형", "자재유형"),
            config.material_types,
        )
        main_pivot.DataFields(1).NumberFormat = "#,##0"
        main_pivot.RefreshTable()

        # 2) 최종 월 피벗 시트 ('pv_XX')
        latest_ws = wb.Worksheets.Add(After=pv_ws)
        latest_ws.Name = latest_sheet_name
        latest_table_name = f"PV_MONTH_{latest_month:02d}"
        latest_pivot = cache.CreatePivotTable(
            TableDestination=latest_ws.Range("A4"),
            TableName=latest_table_name,
        )
        _flag_com_methods(
            latest_pivot,
            "AddDataField",
            "RowAxisLayout",
            "RepeatAllLabels",
            "RefreshTable",
        )
        latest_pivot.ManualUpdate = True

        _get_pivot_field(latest_pivot, header_names, "자재 유형", "자재유형").Orientation = XL_PAGE_FIELD
        _get_pivot_field(latest_pivot, header_names, "자재 그룹 내역").Orientation = XL_PAGE_FIELD

        for pos, names in enumerate(
            (("자재",), ("거래처내역", "거래처 내역"), ("내역",)), 1
        ):
            field_obj = _get_pivot_field(latest_pivot, header_names, *names)
            field_obj.Orientation = XL_ROW_FIELD
            field_obj.Position = pos

        latest_month_field = _get_pivot_field(latest_pivot, header_names, "월")
        latest_month_field.Orientation = XL_COLUMN_FIELD
        latest_month_field.Position = 1

        latest_pivot.AddDataField(
            _get_pivot_field(latest_pivot, header_names, "송장확인수량"),
            "합계 : 송장확인수량",
            XL_SUM,
        )
        latest_pivot.ManualUpdate = False

        latest_pivot = latest_ws.PivotTables(latest_table_name)
        _flag_com_methods(
            latest_pivot, "RowAxisLayout", "RepeatAllLabels", "RefreshTable"
        )
        _configure_pivot_layout(latest_pivot, repeat_labels=True, row_grand=True)
        _apply_page_filter_items(
            _get_pivot_field(latest_pivot, header_names, "자재 유형", "자재유형"),
            config.material_types,
        )
        _apply_latest_month_filter(
            _get_pivot_field(latest_pivot, header_names, "월"),
            latest_month,
        )
        latest_pivot.DataFields(1).NumberFormat = "#,##0"
        latest_pivot.RefreshTable()

        for ws in (pv_ws, latest_ws, raw_ws):
            ws.Cells.EntireColumn.AutoFit()

        try:
            excel.Calculation = XL_CALCULATION_AUTOMATIC
        except Exception:
            pass
        excel.CalculateFull()
        wb.Save()
        return latest_sheet_name


def build_verp_pivots(config: Config) -> None:
    """OneDrive 동기화 간섭을 피해 로컬 임시 폴더에서 피벗을 완성한 뒤 원본 경로에 반영한다."""
    target_file = config.export_file_path
    if not _is_file_unlocked(target_file):
        raise RuntimeError(
            "대상 Excel 파일이 현재 다른 곳에서 열려 있거나 잠겨 있습니다. "
            f"파일을 닫은 뒤 다시 실행하세요.\n파일: {target_file}"
        )

    logger.info("로컬 임시 폴더에서 숨김 Excel 피벗 작업 시작 (OneDrive 간섭 차단)")
    max_attempts = 2
    for attempt in range(1, max_attempts + 1):
        with tempfile.TemporaryDirectory(prefix="zmr007_work_") as tmp_dir:
            work_file = Path(tmp_dir) / target_file.name
            shutil.copy2(target_file, work_file)
            try:
                latest_sheet_name = _create_pivots_in_workbook(work_file, config)
            except Exception as err:
                if attempt < max_attempts and _is_transient_com_error(err):
                    logger.warning(
                        "일시적 Excel COM 오류 감지(시도 %d/%d) -> 2초 후 재시도합니다: %s",
                        attempt,
                        max_attempts,
                        err,
                    )
                    time.sleep(2.0)
                    continue
                raise

            _copy_file_with_retry(work_file, target_file, timeout=20)
            logger.info("RAW / pv / %s 생성 및 저장 완료", latest_sheet_name)
            return


# ==================================================
# PIPELINE ENTRYPOINT (THREAD-SAFE COM)
# ==================================================
def run_pipeline(config: Config) -> Path:
    """전체 파이프라인(SAP 추출 + 자동 열린 Excel 종료 + 피벗 생성)을 실행한다."""
    errors = validate_config(config)
    if errors:
        raise ValueError("\n".join(errors))

    _ensure_pywin32()
    pythoncom.CoInitialize()
    try:
        logger.info("========================================")
        logger.info("ZMR007 AUTOMATION START")
        logger.info("========================================")

        config.base_output_path.mkdir(parents=True, exist_ok=True)
        target_file = config.export_file_path

        if target_file.is_file() and target_file.stat().st_size > 0:
            logger.info("동일 이름의 기존 파일 발견 -> SAP 조회 생략, 피벗 작업만 진행합니다.")
            logger.info("대상 파일: %s", target_file)
        else:
            if target_file.exists():
                logger.warning("0바이트 불완전 파일 삭제 후 재추출: %s", target_file)
                target_file.unlink()

            logger.info("기존 파일 없음 -> SAP 재시작 후 조회/추출을 진행합니다.")
            session = connect_sap(config)
            download_zmr007(session, config)
            wait_for_export_and_close_excel(config)

        build_verp_pivots(config)

        logger.info("========================================")
        logger.info("작업 완료 (결과 파일은 열지 않음): %s", target_file)
        logger.info("========================================")
        return target_file
    finally:
        pythoncom.CoUninitialize()


def main(config: Config | None = None) -> None:
    run_pipeline(config or load_config())


if __name__ == "__main__":
    main()
