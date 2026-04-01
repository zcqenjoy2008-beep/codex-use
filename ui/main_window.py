from __future__ import annotations

import threading
import traceback
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext, ttk

from core.excel_processor import ProcessConfig, ProcessingError, process_excels


class App(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title("成交流水处理工具")
        self.geometry("900x650")

        self.folder1_var = tk.StringVar()
        self.folder2_var = tk.StringVar()
        self.template_var = tk.StringVar()
        self.output_var = tk.StringVar()

        self._build_ui()

    def _build_ui(self) -> None:
        container = ttk.Frame(self, padding=12)
        container.pack(fill="both", expand=True)

        fields = [
            ("成交信息 pb 文件夹", self.folder1_var, self._pick_folder1),
            ("协议回购成交信息 pb 文件夹", self.folder2_var, self._pick_folder2),
            ("Excel 模板文件", self.template_var, self._pick_template),
            ("输出文件路径", self.output_var, self._pick_output),
        ]

        for idx, (label_text, var, cmd) in enumerate(fields):
            ttk.Label(container, text=label_text).grid(row=idx, column=0, sticky="w", pady=6)
            ttk.Entry(container, textvariable=var, width=85).grid(row=idx, column=1, sticky="ew", padx=6)
            ttk.Button(container, text="选择", command=cmd).grid(row=idx, column=2)

        action_frame = ttk.Frame(container)
        action_frame.grid(row=4, column=0, columnspan=3, sticky="w", pady=10)
        ttk.Button(action_frame, text="开始处理", command=self._on_start).pack(side="left", padx=(0, 10))
        ttk.Button(action_frame, text="重置", command=self._on_reset).pack(side="left")

        ttk.Label(container, text="处理日志").grid(row=5, column=0, sticky="w", pady=(10, 6))
        self.log_text = scrolledtext.ScrolledText(container, height=24, state="disabled")
        self.log_text.grid(row=6, column=0, columnspan=3, sticky="nsew")

        container.columnconfigure(1, weight=1)
        container.rowconfigure(6, weight=1)

    def _append_log(self, msg: str) -> None:
        self.log_text.configure(state="normal")
        self.log_text.insert("end", msg + "\n")
        self.log_text.see("end")
        self.log_text.configure(state="disabled")
        self.update_idletasks()

    def _pick_folder1(self) -> None:
        p = filedialog.askdirectory(title="选择 成交信息 pb 文件夹")
        if p:
            self.folder1_var.set(p)

    def _pick_folder2(self) -> None:
        p = filedialog.askdirectory(title="选择 协议回购成交信息 pb 文件夹")
        if p:
            self.folder2_var.set(p)

    def _pick_template(self) -> None:
        p = filedialog.askopenfilename(title="选择 Excel 模板", filetypes=[("Excel", "*.xlsx *.xls")])
        if p:
            self.template_var.set(p)
            if not self.output_var.get():
                default_output = str(Path(p).with_name(Path(p).stem + "_输出.xlsx"))
                self.output_var.set(default_output)

    def _pick_output(self) -> None:
        p = filedialog.asksaveasfilename(
            title="选择输出文件",
            defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx")],
        )
        if p:
            self.output_var.set(p)

    def _on_reset(self) -> None:
        for var in [self.folder1_var, self.folder2_var, self.template_var, self.output_var]:
            var.set("")
        self.log_text.configure(state="normal")
        self.log_text.delete("1.0", "end")
        self.log_text.configure(state="disabled")

    def _validate_inputs(self) -> bool:
        required = [
            ("成交信息 pb 文件夹", self.folder1_var.get()),
            ("协议回购成交信息 pb 文件夹", self.folder2_var.get()),
            ("Excel 模板文件", self.template_var.get()),
            ("输出文件路径", self.output_var.get()),
        ]
        missing = [name for name, value in required if not value]
        if missing:
            messagebox.showerror("参数缺失", f"请先填写: {', '.join(missing)}")
            return False
        return True

    def _on_start(self) -> None:
        if not self._validate_inputs():
            return

        self._append_log("开始处理...")
        thread = threading.Thread(target=self._run_processing, daemon=True)
        thread.start()

    def _run_processing(self) -> None:
        try:
            cfg = ProcessConfig(
                folder1=Path(self.folder1_var.get()),
                folder2=Path(self.folder2_var.get()),
                template_file=Path(self.template_var.get()),
                output_file=Path(self.output_var.get()),
            )
            process_excels(cfg, log=lambda msg: self.after(0, self._append_log, msg))
            self.after(0, messagebox.showinfo, "成功", "处理完成！")
        except ProcessingError as exc:
            self.after(0, self._append_log, f"处理失败: {exc}")
            self.after(0, messagebox.showerror, "失败", str(exc))
        except Exception as exc:
            detail = "".join(traceback.format_exception_only(type(exc), exc)).strip()
            self.after(0, self._append_log, f"未预期异常: {detail}")
            self.after(0, messagebox.showerror, "失败", f"未预期异常: {detail}")


def run_app() -> None:
    app = App()
    app.mainloop()
