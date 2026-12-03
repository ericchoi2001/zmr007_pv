# -*- coding: utf-8 -*-
"""ZMR007 입고내역 집계표 SAP 자동 추출 및 Excel 피벗테이블 생성 스크립트."""

from __future__ import annotations

import gc
import logging
import os
import re
import subprocess
import time
from contextlib import contextmanager
from dataclasses import dataclass
from pathlib import Path
from typing import Iterable, Iterator
from urllib.parse import unquote

import pythoncom
import win32com.client


# ==================================================
# CONFIG
# ==================================================
@dataclass(frozen=True)
class Config:
    saplogon_path: Path = Path(
        r"C:\Program Files (x86)\SAP\FrontEnd\SAPgui\saplogon.exe"
    )
    sap_system_name: str = "ERP Production System [PRD]"
    tcode: str = "ZMR007"
    plant_low: str = "1000"
    plant_high: str = "1000"
    period_low: str = "2026-01"
    period_high: str = "2026-01"
    material_types: tuple[str, ...] = ("VERP",)
    base_output_path: Path = Path(
        r"C:\Users\7370\OneDrive - Anheuser-Busch InBev"
        r"\APAC EA Proc. & Sust_ - General"
        r"\DIRECT\05- Routine Calendar"
        r"\08. Closing Routine"
        r"\입고내역 집계표 (ZMR007)"
    )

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


DEFAULT_CONFIG = Config()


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

PIVOT_SHEET_PATTERN = re.compile(r"^pv(_\d{2})?$", re.IGNORECASE)

logging.basicConfig(
    level=logging.INFO,
    format="[%(asctime)s] %(levelname)s - %(message)s",
    datefmt="%H:%M:%S",
)
logger = logging.getLogger("zmr007")


# ==================================================
# SAP SESSION / CONNECTION
# ==================================================
def _is_process_running(image_name: str) -> bool:
    result = subprocess.run(
        ["tasklist", "/FI", f"IMAGENAME eq {image_name}", "/NH"],
        capture_output=True,
        text=True,
        check=False,
    )
    return image_name.lower() in result.stdout.lower()


def close_existing_sap_sessions(timeout: int = 20) -> None:
    """기존 SAP GUI 세션을 정상 종료 시도 후, 잔여 프로세스를 강제 종료한다."""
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
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
        check=False,
    )

    kill_deadline = time.time() + 10
    while time.time() < kill_deadline and _is_process_running("saplogon.exe"):
        time.sleep(0.5)

    time.sleep(1.0)
    logger.info("기존 SAP 세션 정리 완료")


def connect_sap(config: Config):
    """SAP Logon을 새로 실행하고 대상 시스템에 연결된 세션을 반환한다."""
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
        raise RuntimeError("SAP GUI Scripting Engine 연결 실패")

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

    wait_for_sap_control(session, "wnd[1]/usr/ctxtDY_PATH", timeout=30)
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
        # 혹시 지연 실행으로 Excel이 뒤늦게 열렸다면 다시 닫기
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


def _col_letter(col_num: int) -> str:
    result = ""
    while col_num:
        col_num, remainder = divmod(col_num - 1, 26)
        result = chr(65 + remainder) + result
    return result


def _normalize_name(value: object) -> str:
    return "".join(str(value).split()).lower()


def _get_pivot_field(pivot, *candidate_names: str):
    wanted = {_normalize_name(name) for name in candidate_names}
    for idx in range(1, pivot.PivotFields().Count + 1):
        field = pivot.PivotFields(idx)
        if _normalize_name(field.Name) in wanted:
            return field
    raise RuntimeError(f"피벗 필드를 찾을 수 없습니다: {candidate_names}")


def _set_page_filter(pivot, field_names: tuple[str, ...], item_names: tuple[str, ...]):
    field = _get_pivot_field(pivot, *field_names)
    field.Orientation = XL_PAGE_FIELD
    field.ClearAllFilters()

    targets = [str(name).strip().upper() for name in item_names if str(name).strip()]
    if not targets:
        return field

    available: dict[str, str] = {}
    for idx in range(1, field.PivotItems().Count + 1):
        actual_name = str(field.PivotItems(idx).Name)
        available[actual_name.strip().upper()] = actual_name

    matched = [available[t] for t in targets if t in available]
    if not matched:
        logger.warning(
            "필터 항목 없음 - %s: %s (전체 항목 유지)", field.Name, item_names
        )
        return field

    if len(matched) == 1:
        field.CurrentPage = matched[0]
    else:
        field.EnableMultiplePageItems = True
        matched_set = set(matched)
        for idx in range(1, field.PivotItems().Count + 1):
            item = field.PivotItems(idx)
            try:
                item.Visible = str(item.Name) in matched_set
            except Exception:
                pass

    return field


def _set_latest_month_only(month_field, latest_month: int) -> None:
    month_field.ClearAllFilters()
    month_field.Orientation = XL_COLUMN_FIELD
    month_field.Position = 1

    target = str(int(latest_month))
    target_variants = {target, f"{target}.0", f"{int(latest_month):02d}"}

    matching_item = None
    for idx in range(1, month_field.PivotItems().Count + 1):
        item = month_field.PivotItems(idx)
        if str(item.Name).strip() in target_variants:
            matching_item = item
            break

    if matching_item is None:
        raise RuntimeError(f"최종 월({latest_month}) 항목을 피벗에서 찾을 수 없습니다.")

    matching_item.Visible = True
    for idx in range(1, month_field.PivotItems().Count + 1):
        item = month_field.PivotItems(idx)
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

    for idx in range(1, pivot.RowFields.Count + 1):
        pivot.RowFields(idx).Subtotals = (False,) * 12


def _locate_raw_sheet(wb):
    for idx in range(1, wb.Worksheets.Count + 1):
        ws = wb.Worksheets(idx)
        if str(ws.Name).strip().lower() == "raw":
            return ws
    raw_ws = wb.Worksheets(1)
    raw_ws.Name = "raw"
    return raw_ws


def _detect_header(raw_ws) -> tuple[int, dict[str, int]]:
    required = {_normalize_name("송장확인금액"), _normalize_name("월")}
    for candidate_row in (2, 1):
        last_col = raw_ws.Cells(candidate_row, raw_ws.Columns.Count).End(XL_TO_LEFT).Column
        header_map: dict[str, int] = {}
        for col in range(1, last_col + 1):
            val = raw_ws.Cells(candidate_row, col).Value
            if val is not None:
                header_map[_normalize_name(val)] = col
        if required.issubset(header_map):
            return candidate_row, header_map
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

    # 연도 컬럼이 있으면 (연도, 월) 기준으로 연도 경계(12월 -> 1월)까지 정확히 판별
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

    # 연도 컬럼이 없고 설정된 종료 월이 실제 데이터에 존재하면 해당 월을 우선 사용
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


def build_verp_pivots(config: Config) -> None:
    """숨김 Excel에서 RAW 정리 및 메인/최종월 피벗테이블을 생성해 저장한다."""
    logger.info("숨김 Excel에서 RAW / PV / 최종 월 PV 작업 시작")

    with _hidden_excel_session(config.export_file_path) as (excel, wb):
        raw_ws = _locate_raw_sheet(wb)
        header_row, header_map = _detect_header(raw_ws)

        amount_col = header_map[_normalize_name("송장확인금액")]
        month_col = header_map[_normalize_name("월")]

        if header_row == 1:
            raw_ws.Rows(1).Insert()
            header_row = 2

        data_start_row = header_row + 1
        last_col = raw_ws.Cells(header_row, raw_ws.Columns.Count).End(XL_TO_LEFT).Column
        # 월 컬럼 기준으로 실제 데이터 마지막 행을 산출(하단 요약행 중복 합산 방지)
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

        # 1) 메인 피벗 시트 ('pv')
        pv_ws = wb.Worksheets.Add(Before=raw_ws)
        pv_ws.Name = "pv"
        main_pivot = cache.CreatePivotTable(
            TableDestination=pv_ws.Range("A5"), TableName="PV_MAIN"
        )
        _set_page_filter(main_pivot, ("자재 유형", "자재유형"), config.material_types)
        _get_pivot_field(main_pivot, "자재 그룹").Orientation = XL_PAGE_FIELD
        _get_pivot_field(main_pivot, "자재 그룹 내역").Orientation = XL_PAGE_FIELD

        month_field = _get_pivot_field(main_pivot, "월")
        month_field.Orientation = XL_COLUMN_FIELD
        month_field.Position = 1

        for pos, names in enumerate((("자재",), ("내역",)), 1):
            field = _get_pivot_field(main_pivot, *names)
            field.Orientation = XL_ROW_FIELD
            field.Position = pos

        main_pivot.AddDataField(
            _get_pivot_field(main_pivot, "송장확인수량"),
            "합계 : 송장확인수량",
            XL_SUM,
        )
        _configure_pivot_layout(main_pivot, repeat_labels=True, row_grand=False)
        main_pivot.DataFields(1).NumberFormat = "#,##0"
        main_pivot.RefreshTable()

        # 2) 최종 월 피벗 시트 ('pv_XX')
        latest_ws = wb.Worksheets.Add(After=pv_ws)
        latest_ws.Name = latest_sheet_name
        latest_pivot = cache.CreatePivotTable(
            TableDestination=latest_ws.Range("A4"),
            TableName=f"PV_MONTH_{latest_month:02d}",
        )
        _set_page_filter(latest_pivot, ("자재 유형", "자재유형"), config.material_types)
        _get_pivot_field(latest_pivot, "자재 그룹 내역").Orientation = XL_PAGE_FIELD

        for pos, names in enumerate(
            (("자재",), ("거래처내역", "거래처 내역"), ("내역",)), 1
        ):
            field = _get_pivot_field(latest_pivot, *names)
            field.Orientation = XL_ROW_FIELD
            field.Position = pos

        latest_month_field = _get_pivot_field(latest_pivot, "월")
        _set_latest_month_only(latest_month_field, latest_month)

        latest_pivot.AddDataField(
            _get_pivot_field(latest_pivot, "송장확인수량"),
            "합계 : 송장확인수량",
            XL_SUM,
        )
        _configure_pivot_layout(latest_pivot, repeat_labels=True, row_grand=True)
        latest_pivot.DataFields(1).NumberFormat = "#,##0"
        latest_pivot.RefreshTable()

        for ws in (pv_ws, latest_ws, raw_ws):
            ws.Cells.EntireColumn.AutoFit()

        excel.CalculateFull()
        wb.Save()
        logger.info("RAW / pv / %s 생성 및 저장 완료", latest_sheet_name)


# ==================================================
# MAIN
# ==================================================
def main(config: Config = DEFAULT_CONFIG) -> None:
    logger.info("========================================")
    logger.info("ZMR007 AUTOMATION START")
    logger.info("========================================")

    config.base_output_path.mkdir(parents=True, exist_ok=True)
    target_file = config.export_file_path

    if target_file.is_file() and target_file.stat().st_size > 0:
        logger.info("동일 이름의 기존 파일 발견 -> SAP 조회 생략, 피벗 작업만 진행합니다.")
        logger.info("대상 파일: %s", target_file)
    else:
        # 0바이트 잔여 파일이 남아 있으면 SAP 덮어쓰기 팝업 방지를 위해 선삭제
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


if __name__ == "__main__":
    main()
