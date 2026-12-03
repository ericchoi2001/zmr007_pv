# -*- coding: utf-8 -*-
"""ZMR007 입고내역 집계표 자동화 GUI 런처 (.pyw 더블클릭 / 바탕화면 바로가기 실행용)."""

from __future__ import annotations

import logging
import os
import queue
import sys
import threading
import tkinter as tk
import traceback
from pathlib import Path
from tkinter import filedialog, messagebox, scrolledtext, ttk

# .pyw 더블클릭 실행 시 작업 디렉터리와 무관하게 같은 폴더의 모듈을 찾도록 보장
SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from zmr007_pivot import (  # noqa: E402
    CONFIG_FILE_PATH,
    HAS_PYWIN32,
    Config,
    default_current_month,
    default_previous_month,
    default_ytd_start_month,
    load_config,
    logger,
    run_pipeline,
    save_config,
    validate_config,
)


class QueueLogHandler(logging.Handler):
    """백그라운드 스레드의 로그를 UI 스레드 큐로 안전하게 전달한다."""

    def __init__(self, log_queue: queue.Queue[str]) -> None:
        super().__init__()
        self._queue = log_queue
        self.setFormatter(
            logging.Formatter("[%(asctime)s] %(levelname)s - %(message)s", "%H:%M:%S")
        )

    def emit(self, record: logging.LogRecord) -> None:
        try:
            self._queue.put_nowait(self.format(record))
        except Exception:
            pass


def _find_pythonw_executable() -> Path:
    exe = Path(sys.executable)
    if exe.name.lower() == "python.exe":
        candidate = exe.with_name("pythonw.exe")
        if candidate.is_file():
            return candidate
    return exe


def create_desktop_shortcut() -> Path:
    """cmd/배치파일을 거치지 않고 pythonw.exe로 바로 실행되는 바탕화면 바로가기(.lnk)를 생성한다."""
    if not HAS_PYWIN32:
        raise RuntimeError("바로가기 생성에는 pywin32가 필요합니다. (pip install pywin32)")

    import win32com.client

    shell = win32com.client.Dispatch("WScript.Shell")
    desktop = Path(shell.SpecialFolders("Desktop"))
    shortcut_path = desktop / "ZMR007 입고내역 집계표 자동화.lnk"

    target_script = SCRIPT_DIR / "zmr007_gui.pyw"
    pythonw = _find_pythonw_executable()

    shortcut = shell.CreateShortCut(str(shortcut_path))
    shortcut.Targetpath = str(pythonw)
    shortcut.Arguments = f'"{target_script}"'
    shortcut.WorkingDirectory = str(SCRIPT_DIR)
    shortcut.Description = "ZMR007 SAP 자동 추출 및 피벗 생성"
    shortcut.save()
    return shortcut_path


class Zmr007App:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("ZMR007 입고내역 집계표 자동화")
        self.root.geometry("760x660")
        self.root.minsize(680, 580)

        self._running = False
        self._last_result_file: Path | None = None
        self._log_queue: queue.Queue[str] = queue.Queue()

        self._queue_handler = QueueLogHandler(self._log_queue)
        logger.addHandler(self._queue_handler)

        cfg = load_config(CONFIG_FILE_PATH)
        self.var_period_low = tk.StringVar(value=cfg.period_low)
        self.var_period_high = tk.StringVar(value=cfg.period_high)
        self.var_plant_low = tk.StringVar(value=cfg.plant_low)
        self.var_plant_high = tk.StringVar(value=cfg.plant_high)
        self.var_materials = tk.StringVar(value=", ".join(cfg.material_types))
        self.var_output_dir = tk.StringVar(value=str(cfg.base_output_path))
        self.var_sap_system = tk.StringVar(value=cfg.sap_system_name)
        self.var_sap_path = tk.StringVar(value=str(cfg.saplogon_path))
        self.var_tcode = tk.StringVar(value=cfg.tcode)
        self.var_preview = tk.StringVar(value="")

        self._build_ui()
        self._bind_preview_updates()
        self._update_preview()
        self._poll_log_queue()

        self.root.protocol("WM_DELETE_WINDOW", self._on_close)

        if not HAS_PYWIN32:
            self._append_log(
                "[주의] pywin32 패키지가 설치되어 있지 않습니다. "
                "터미널에서 'pip install pywin32' 실행 후 사용하세요."
            )

    def _build_ui(self) -> None:
        outer = ttk.Frame(self.root, padding=14)
        outer.pack(fill=tk.BOTH, expand=True)

        # 1) 조회 조건
        query_frame = ttk.LabelFrame(outer, text="조회 조건", padding=10)
        query_frame.pack(fill=tk.X, pady=(0, 10))
        query_frame.columnconfigure(1, weight=1)
        query_frame.columnconfigure(3, weight=1)

        ttk.Label(query_frame, text="조회 기간 (YYYY-MM)").grid(
            row=0, column=0, sticky=tk.W, padx=(0, 8), pady=4
        )
        period_box = ttk.Frame(query_frame)
        period_box.grid(row=0, column=1, columnspan=3, sticky=tk.EW, pady=4)
        ttk.Entry(period_box, textvariable=self.var_period_low, width=12).pack(
            side=tk.LEFT
        )
        ttk.Label(period_box, text=" ~ ").pack(side=tk.LEFT)
        ttk.Entry(period_box, textvariable=self.var_period_high, width=12).pack(
            side=tk.LEFT
        )
        ttk.Button(
            period_box, text="1월~전월", width=9, command=self._set_ytd_period
        ).pack(side=tk.LEFT, padx=(10, 4))
        ttk.Button(
            period_box, text="전월 단월", width=9, command=self._set_prev_month
        ).pack(side=tk.LEFT, padx=(0, 4))
        ttk.Button(
            period_box, text="당월", width=7, command=self._set_curr_month
        ).pack(side=tk.LEFT)

        ttk.Label(query_frame, text="플랜트 (LOW ~ HIGH)").grid(
            row=1, column=0, sticky=tk.W, padx=(0, 8), pady=4
        )
        plant_box = ttk.Frame(query_frame)
        plant_box.grid(row=1, column=1, sticky=tk.W, pady=4)
        ttk.Entry(plant_box, textvariable=self.var_plant_low, width=10).pack(
            side=tk.LEFT
        )
        ttk.Label(plant_box, text=" ~ ").pack(side=tk.LEFT)
        ttk.Entry(plant_box, textvariable=self.var_plant_high, width=10).pack(
            side=tk.LEFT
        )

        ttk.Label(query_frame, text="자재 유형 (쉼표 구분)").grid(
            row=1, column=2, sticky=tk.E, padx=(16, 8), pady=4
        )
        ttk.Entry(query_frame, textvariable=self.var_materials, width=20).grid(
            row=1, column=3, sticky=tk.EW, pady=4
        )

        # 2) 경로 및 SAP 설정
        env_frame = ttk.LabelFrame(outer, text="저장 경로 및 SAP 설정", padding=10)
        env_frame.pack(fill=tk.X, pady=(0, 10))
        env_frame.columnconfigure(1, weight=1)

        ttk.Label(env_frame, text="저장 폴더").grid(
            row=0, column=0, sticky=tk.W, padx=(0, 8), pady=4
        )
        ttk.Entry(env_frame, textvariable=self.var_output_dir).grid(
            row=0, column=1, sticky=tk.EW, pady=4
        )
        dir_btns = ttk.Frame(env_frame)
        dir_btns.grid(row=0, column=2, sticky=tk.E, padx=(6, 0), pady=4)
        ttk.Button(dir_btns, text="찾아보기", width=9, command=self._browse_output_dir).pack(
            side=tk.LEFT
        )
        ttk.Button(dir_btns, text="폴더 열기", width=9, command=self._open_output_dir).pack(
            side=tk.LEFT, padx=(4, 0)
        )

        ttk.Label(env_frame, text="SAP 시스템명").grid(
            row=1, column=0, sticky=tk.W, padx=(0, 8), pady=4
        )
        sys_box = ttk.Frame(env_frame)
        sys_box.grid(row=1, column=1, columnspan=2, sticky=tk.EW, pady=4)
        sys_box.columnconfigure(0, weight=1)
        ttk.Entry(sys_box, textvariable=self.var_sap_system).grid(
            row=0, column=0, sticky=tk.EW
        )
        ttk.Label(sys_box, text="T-Code").grid(row=0, column=1, padx=(12, 6))
        ttk.Entry(sys_box, textvariable=self.var_tcode, width=12).grid(
            row=0, column=2, sticky=tk.E
        )

        ttk.Label(env_frame, text="SAP Logon 경로").grid(
            row=2, column=0, sticky=tk.W, padx=(0, 8), pady=4
        )
        ttk.Entry(env_frame, textvariable=self.var_sap_path).grid(
            row=2, column=1, sticky=tk.EW, pady=4
        )
        ttk.Button(
            env_frame, text="찾아보기", width=9, command=self._browse_sap_path
        ).grid(row=2, column=2, sticky=tk.E, padx=(6, 0), pady=4)

        # 3) 대상 파일 상태 미리보기
        preview_frame = ttk.Frame(outer)
        preview_frame.pack(fill=tk.X, pady=(0, 10))
        self.lbl_preview = ttk.Label(
            preview_frame, textvariable=self.var_preview, foreground="#1f4e79"
        )
        self.lbl_preview.pack(anchor=tk.W)

        # 4) 실행 버튼 영역
        action_frame = ttk.Frame(outer)
        action_frame.pack(fill=tk.X, pady=(0, 10))

        self.btn_run = ttk.Button(
            action_frame, text="실행 시작", width=14, command=self._on_run
        )
        self.btn_run.pack(side=tk.LEFT)

        self.btn_save = ttk.Button(
            action_frame, text="설정 저장", width=11, command=self._on_save_config
        )
        self.btn_save.pack(side=tk.LEFT, padx=(6, 0))

        self.btn_open_result = ttk.Button(
            action_frame,
            text="결과 파일 열기",
            width=13,
            command=self._open_result_file,
            state=tk.DISABLED,
        )
        self.btn_open_result.pack(side=tk.LEFT, padx=(6, 0))

        self.btn_shortcut = ttk.Button(
            action_frame,
            text="바탕화면 바로가기 생성",
            command=self._on_create_shortcut,
        )
        self.btn_shortcut.pack(side=tk.RIGHT)

        self.progress = ttk.Progressbar(outer, mode="indeterminate")
        self.progress.pack(fill=tk.X, pady=(0, 10))

        # 5) 실시간 로그 창
        log_frame = ttk.LabelFrame(outer, text="진행 로그", padding=6)
        log_frame.pack(fill=tk.BOTH, expand=True)

        self.txt_log = scrolledtext.ScrolledText(
            log_frame,
            state=tk.DISABLED,
            wrap=tk.WORD,
            font=("Consolas", 9),
            height=14,
        )
        self.txt_log.pack(fill=tk.BOTH, expand=True)

    def _bind_preview_updates(self) -> None:
        for var in (self.var_period_low, self.var_period_high, self.var_output_dir):
            var.trace_add("write", lambda *_: self._update_preview())

    def _build_config_from_ui(self) -> Config:
        materials = tuple(
            item.strip()
            for item in self.var_materials.get().split(",")
            if item.strip()
        )
        return Config(
            saplogon_path=Path(self.var_sap_path.get().strip()),
            sap_system_name=self.var_sap_system.get().strip(),
            tcode=self.var_tcode.get().strip(),
            plant_low=self.var_plant_low.get().strip(),
            plant_high=self.var_plant_high.get().strip(),
            period_low=self.var_period_low.get().strip(),
            period_high=self.var_period_high.get().strip(),
            material_types=materials,
            base_output_path=Path(self.var_output_dir.get().strip()),
        )

    def _update_preview(self) -> None:
        cfg = self._build_config_from_ui()
        target = cfg.export_file_path
        if target.is_file() and target.stat().st_size > 0:
            self.var_preview.set(
                f"대상 파일: {cfg.export_filename}  "
                "(기존 파일 존재 -> SAP 조회 생략, 피벗 작업만 실행)"
            )
            self.btn_open_result.config(state=tk.NORMAL)
            self._last_result_file = target
        else:
            self.var_preview.set(
                f"대상 파일: {cfg.export_filename}  "
                "(신규 파일 -> SAP 재시작 조회 후 피벗 실행)"
            )
            if not self._running:
                self.btn_open_result.config(state=tk.DISABLED)

    def _set_ytd_period(self) -> None:
        self.var_period_low.set(default_ytd_start_month())
        self.var_period_high.set(default_previous_month())

    def _set_prev_month(self) -> None:
        m = default_previous_month()
        self.var_period_low.set(m)
        self.var_period_high.set(m)

    def _set_curr_month(self) -> None:
        m = default_current_month()
        self.var_period_low.set(m)
        self.var_period_high.set(m)

    def _browse_output_dir(self) -> None:
        initial = self.var_output_dir.get().strip()
        selected = filedialog.askdirectory(
            title="엑셀 저장 폴더 선택",
            initialdir=initial if Path(initial).exists() else str(Path.home()),
        )
        if selected:
            self.var_output_dir.set(selected)

    def _open_output_dir(self) -> None:
        folder = Path(self.var_output_dir.get().strip())
        if not folder.exists():
            messagebox.showwarning("폴더 없음", f"폴더가 아직 존재하지 않습니다:\n{folder}")
            return
        os.startfile(str(folder))

    def _browse_sap_path(self) -> None:
        selected = filedialog.askopenfilename(
            title="saplogon.exe 선택",
            filetypes=[("SAP Logon", "saplogon.exe"), ("실행 파일", "*.exe")],
        )
        if selected:
            self.var_sap_path.set(selected)

    def _on_save_config(self) -> None:
        cfg = self._build_config_from_ui()
        save_config(cfg, CONFIG_FILE_PATH)
        self._append_log(f"설정 저장 완료: {CONFIG_FILE_PATH}")
        messagebox.showinfo("저장 완료", "현재 설정이 저장되었습니다.")

    def _on_create_shortcut(self) -> None:
        try:
            shortcut_path = create_desktop_shortcut()
            self._append_log(f"바탕화면 바로가기 생성 완료: {shortcut_path}")
            messagebox.showinfo(
                "바로가기 생성 완료",
                "바탕화면에 바로가기를 생성했습니다.\n"
                "배치파일(.bat) 없이 아이콘 더블클릭으로 실행할 수 있습니다.\n\n"
                f"{shortcut_path}",
            )
        except Exception as err:
            messagebox.showerror("바로가기 생성 실패", str(err))

    def _open_result_file(self) -> None:
        target = self._last_result_file or self._build_config_from_ui().export_file_path
        if not target.is_file():
            messagebox.showwarning("파일 없음", f"결과 파일을 찾을 수 없습니다:\n{target}")
            return
        os.startfile(str(target))

    def _on_run(self) -> None:
        if self._running:
            return

        cfg = self._build_config_from_ui()
        errors = validate_config(cfg)
        if errors:
            messagebox.showerror("입력/환경 확인 필요", "\n".join(errors))
            return

        save_config(cfg, CONFIG_FILE_PATH)
        self._set_running(True)
        self._append_log("-" * 55)

        worker = threading.Thread(target=self._run_worker, args=(cfg,), daemon=True)
        worker.start()

    def _run_worker(self, cfg: Config) -> None:
        try:
            result_file = run_pipeline(cfg)
            self.root.after(0, lambda: self._on_run_success(result_file))
        except Exception as err:
            logger.error("작업 실패: %s\n%s", err, traceback.format_exc())
            err_msg = str(err)
            self.root.after(0, lambda: self._on_run_error(err_msg))

    def _on_run_success(self, result_file: Path) -> None:
        self._last_result_file = result_file
        self._set_running(False)
        self._update_preview()
        self.btn_open_result.config(state=tk.NORMAL)
        messagebox.showinfo(
            "작업 완료",
            f"집계표 피벗 작업이 완료되었습니다.\n\n파일: {result_file}",
        )

    def _on_run_error(self, error_message: str) -> None:
        self._set_running(False)
        self._update_preview()
        messagebox.showerror("작업 실패", error_message)

    def _set_running(self, running: bool) -> None:
        self._running = running
        state = tk.DISABLED if running else tk.NORMAL
        self.btn_run.config(state=state)
        self.btn_save.config(state=state)
        self.btn_shortcut.config(state=state)
        if running:
            self.btn_open_result.config(state=tk.DISABLED)
            self.progress.start(12)
        else:
            self.progress.stop()

    def _append_log(self, text: str) -> None:
        self.txt_log.config(state=tk.NORMAL)
        self.txt_log.insert(tk.END, text + "\n")
        self.txt_log.see(tk.END)
        self.txt_log.config(state=tk.DISABLED)

    def _poll_log_queue(self) -> None:
        while True:
            try:
                msg = self._log_queue.get_nowait()
            except queue.Empty:
                break
            self._append_log(msg)
        self.root.after(100, self._poll_log_queue)

    def _on_close(self) -> None:
        if self._running:
            if not messagebox.askyesno(
                "종료 확인", "현재 작업이 진행 중입니다. 창을 닫으시겠습니까?"
            ):
                return
        logger.removeHandler(self._queue_handler)
        self.root.destroy()


def main() -> None:
    root = tk.Tk()
    try:
        style = ttk.Style(root)
        if "vista" in style.theme_names():
            style.theme_use("vista")
    except Exception:
        pass
    Zmr007App(root)
    root.mainloop()


if __name__ == "__main__":
    main()
