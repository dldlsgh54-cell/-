from __future__ import annotations

import copy
import queue
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from typing import Any

import yaml

from flow_batch import DEFAULT_CONFIG, load_config, run_batch, setup_browser


APP_STATE = Path("flow_gui_state.yaml")
CATEGORIES = [
    "숏츠",
    "네이버 블로그",
    "애드샌스 블로그",
    "유튜브",
    "기타",
]
OPTIONAL_CATEGORIES = {"기타"}


class FlowBatchGui(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title("Google Flow 이미지 자동 생성")
        self.geometry("920x520")
        self.minsize(860, 480)

        self.log_queue: queue.Queue[str] = queue.Queue()
        self.is_running = False
        self.base_config = load_config(DEFAULT_CONFIG)
        self.entries: dict[str, dict[str, tk.StringVar]] = {}

        self._build_ui()
        self._load_state()
        self.protocol("WM_DELETE_WINDOW", self._on_close)
        self.after(150, self._drain_log_queue)

    def _build_ui(self) -> None:
        root = ttk.Frame(self, padding=16)
        root.pack(fill="both", expand=True)

        title = ttk.Label(root, text="카테고리별 이미지 프롬프트 실행", font=("", 14, "bold"))
        title.pack(anchor="w")

        table = ttk.Frame(root)
        table.pack(fill="x", pady=(14, 10))

        ttk.Label(table, text="구분", width=16).grid(row=0, column=0, sticky="w", padx=(0, 8), pady=4)
        ttk.Label(table, text="프롬프트 Excel").grid(row=0, column=1, sticky="w", padx=4, pady=4)
        ttk.Label(table, text="저장 경로").grid(row=0, column=3, sticky="w", padx=4, pady=4)

        table.columnconfigure(1, weight=1)
        table.columnconfigure(3, weight=1)

        for row, category in enumerate(CATEGORIES, start=1):
            excel_var = tk.StringVar()
            output_var = tk.StringVar(value="" if category in OPTIONAL_CATEGORIES else str(Path("generated-images") / category))
            self.entries[category] = {"excel": excel_var, "output": output_var}

            ttk.Label(table, text=category, width=16).grid(row=row, column=0, sticky="w", padx=(0, 8), pady=5)

            ttk.Entry(table, textvariable=excel_var).grid(row=row, column=1, sticky="ew", padx=4, pady=5)
            ttk.Button(
                table,
                text="찾기",
                command=lambda name=category: self._pick_excel(name),
                width=8,
            ).grid(row=row, column=2, padx=(2, 12), pady=5)

            ttk.Entry(table, textvariable=output_var).grid(row=row, column=3, sticky="ew", padx=4, pady=5)
            ttk.Button(
                table,
                text="폴더",
                command=lambda name=category: self._pick_output(name),
                width=8,
            ).grid(row=row, column=4, padx=(2, 0), pady=5)

        controls = ttk.Frame(root)
        controls.pack(fill="x", pady=(4, 10))

        self.category_var = tk.StringVar(value=CATEGORIES[0])
        ttk.Label(controls, text="실행할 구분").pack(side="left")
        ttk.Combobox(
            controls,
            textvariable=self.category_var,
            values=CATEGORIES,
            state="readonly",
            width=18,
        ).pack(side="left", padx=(8, 16))

        self.setup_button = ttk.Button(controls, text="Flow 로그인/준비", command=self._run_setup)
        self.setup_button.pack(side="left", padx=(0, 8))

        self.run_button = ttk.Button(controls, text="선택 구분 실행", command=self._run_selected)
        self.run_button.pack(side="left", padx=(0, 8))

        self.run_all_button = ttk.Button(controls, text="전체 실행", command=self._run_all)
        self.run_all_button.pack(side="left")

        self.save_button = ttk.Button(controls, text="설정 저장", command=self._save_state)
        self.save_button.pack(side="right")

        self.log = tk.Text(root, height=12, wrap="word")
        self.log.pack(fill="both", expand=True)
        self._log("Excel 파일과 저장 경로를 지정한 뒤 실행할 구분을 선택하세요.")

    def _pick_excel(self, category: str) -> None:
        path = filedialog.askopenfilename(
            title=f"{category} 프롬프트 Excel 선택",
            filetypes=[("Excel files", "*.xlsx *.xlsm"), ("All files", "*.*")],
        )
        if path:
            self.entries[category]["excel"].set(path)
            self._save_state(silent=True)

    def _pick_output(self, category: str) -> None:
        path = filedialog.askdirectory(title=f"{category} 저장 폴더 선택")
        if path:
            self.entries[category]["output"].set(path)
            self._save_state(silent=True)

    def _run_setup(self) -> None:
        self._run_worker("Flow 로그인/준비", lambda: setup_browser(self.base_config))

    def _run_selected(self) -> None:
        category = self.category_var.get()
        job = self._build_job(category, show_warning=True)
        if not job:
            return

        self._save_state(silent=True)
        self._run_worker(category, lambda: run_batch(job))

    def _run_all(self) -> None:
        jobs: list[tuple[str, dict[str, Any]]] = []
        missing_paths: list[str] = []

        for category in CATEGORIES:
            excel_path = self.entries[category]["excel"].get().strip()
            if not excel_path:
                continue
            if not Path(excel_path).exists():
                missing_paths.append(f"{category}: {excel_path}")
                continue
            job = self._build_job(category, show_warning=False)
            if job:
                jobs.append((category, job))

        if missing_paths:
            messagebox.showwarning("Excel 확인", "찾을 수 없는 Excel 파일이 있습니다.\n\n" + "\n".join(missing_paths))
            return
        if not jobs:
            messagebox.showwarning("실행할 항목 없음", "Excel 파일이 지정된 구분이 없습니다.")
            return

        self._save_state(silent=True)
        labels = ", ".join(category for category, _ in jobs)
        self._run_worker("전체 실행", lambda: self._run_jobs(jobs), start_message=f"[전체 실행] 시작: {labels}")

    def _build_job(self, category: str, show_warning: bool) -> dict[str, Any] | None:
        excel_path = self.entries[category]["excel"].get().strip()
        output_dir = self.entries[category]["output"].get().strip()

        if not excel_path:
            if show_warning:
                messagebox.showwarning("Excel 필요", f"{category} 프롬프트 Excel 파일을 선택해 주세요.")
            return
        if not Path(excel_path).exists():
            if show_warning:
                messagebox.showwarning("Excel 확인", f"Excel 파일을 찾을 수 없습니다.\n{excel_path}")
            return
        if not output_dir:
            if category in OPTIONAL_CATEGORIES:
                if show_warning:
                    messagebox.showwarning("저장 경로 필요", f"{category} 저장 경로를 선택해 주세요.")
                return
            else:
                output_dir = str(Path("generated-images") / category)
                self.entries[category]["output"].set(output_dir)

        config = copy.deepcopy(self.base_config)
        config["excel_path"] = excel_path
        config["output_dir"] = output_dir
        config.setdefault("generation", {})["resume_state_path"] = f".flow-batch-state-{safe_key(category)}.json"
        return config

    def _run_jobs(self, jobs: list[tuple[str, dict[str, Any]]]) -> None:
        for category, config in jobs:
            self.log_queue.put(f"[{category}] 실행 중")
            run_batch(config)
            self.log_queue.put(f"[{category}] 완료")

    def _run_worker(self, label: str, target: Any, start_message: str | None = None) -> None:
        if self.is_running:
            messagebox.showinfo("실행 중", "현재 작업이 끝난 뒤 다시 실행해 주세요.")
            return

        self.is_running = True
        self._set_buttons(False)
        self._log(start_message or f"[{label}] 시작")

        def wrapped() -> None:
            try:
                target()
                self.log_queue.put(f"[{label}] 완료")
            except Exception as exc:
                self.log_queue.put(f"[{label}] 오류: {exc}")
            finally:
                self.log_queue.put("__DONE__")

        threading.Thread(target=wrapped, daemon=True).start()

    def _set_buttons(self, enabled: bool) -> None:
        state = "normal" if enabled else "disabled"
        self.setup_button.configure(state=state)
        self.run_button.configure(state=state)
        self.run_all_button.configure(state=state)
        self.save_button.configure(state=state)

    def _drain_log_queue(self) -> None:
        while True:
            try:
                message = self.log_queue.get_nowait()
            except queue.Empty:
                break

            if message == "__DONE__":
                self.is_running = False
                self._set_buttons(True)
            else:
                self._log(message)
        self.after(150, self._drain_log_queue)

    def _log(self, message: str) -> None:
        self.log.insert("end", f"{message}\n")
        self.log.see("end")

    def _save_state(self, silent: bool = False) -> None:
        data = {
            category: {
                "excel": values["excel"].get(),
                "output": values["output"].get(),
            }
            for category, values in self.entries.items()
        }
        APP_STATE.write_text(yaml.safe_dump(data, allow_unicode=True, sort_keys=False), encoding="utf-8")
        if not silent:
            self._log("설정을 저장했습니다.")

    def _load_state(self) -> None:
        if not APP_STATE.exists():
            return
        data = yaml.safe_load(APP_STATE.read_text(encoding="utf-8")) or {}
        for category, values in data.items():
            if category not in self.entries:
                continue
            self.entries[category]["excel"].set(values.get("excel", ""))
            output = values.get("output", "")
            default_optional_output = str(Path("generated-images") / category)
            if category in OPTIONAL_CATEGORIES and output == default_optional_output:
                output = ""
            self.entries[category]["output"].set(output)

    def _on_close(self) -> None:
        self._save_state(silent=True)
        self.destroy()


def safe_key(value: str) -> str:
    return "".join(ch if ch.isalnum() else "_" for ch in value).strip("_") or "default"


if __name__ == "__main__":
    FlowBatchGui().mainloop()
