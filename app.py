from __future__ import annotations

import os
import queue
import subprocess
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from converter import ConversionResult, DependencyMissingError, convert_pdf_to_docx


class PdfToWordApp:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("PDF 转 Word")
        self.root.geometry("1120x760")
        self.root.minsize(980, 660)
        self.root.configure(bg="#eef4ff")

        self.files: list[Path] = []
        self.event_queue: queue.Queue[tuple[str, object]] = queue.Queue()
        self.is_converting = False
        self.completed_count = 0
        self.start_buttons: list[tk.Button] = []

        self.output_dir = tk.StringVar(value=str(Path.home() / "Desktop" / "pdf-to-word-output"))
        self.status_text = tk.StringVar(value="请选择 PDF 文件，然后点击立即转换。")
        self.status_card_text = tk.StringVar(value="就绪")
        self.file_count_text = tk.StringVar(value="0 个文件")
        self.output_hint_text = tk.StringVar(value="")
        self.progress_text = tk.StringVar(value="0 / 0")

        self._configure_styles()
        self._build_layout()
        self._update_summary()
        self.output_dir.trace_add("write", self._on_output_dir_change)
        self.root.after(120, self._process_events)

    def _configure_styles(self) -> None:
        style = ttk.Style()
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass

        style.configure(
            "Treeview",
            background="#ffffff",
            foreground="#16324f",
            fieldbackground="#ffffff",
            borderwidth=0,
            rowheight=34,
            font=("Microsoft YaHei UI", 10),
        )
        style.configure(
            "Treeview.Heading",
            background="#eef5ff",
            foreground="#214265",
            borderwidth=0,
            relief="flat",
            font=("Microsoft YaHei UI", 10, "bold"),
        )
        style.map("Treeview", background=[("selected", "#d7e8ff")], foreground=[("selected", "#0e2542")])
        style.configure(
            "Accent.Horizontal.TProgressbar",
            troughcolor="#dbe7ff",
            bordercolor="#dbe7ff",
            background="#2f7df4",
            lightcolor="#2f7df4",
            darkcolor="#2f7df4",
        )

    def _build_layout(self) -> None:
        outer = tk.Frame(self.root, bg="#eef4ff", padx=16, pady=16)
        outer.pack(fill=tk.BOTH, expand=True)

        self._build_hero(outer)
        self._build_main_card(outer)

    def _build_hero(self, parent: tk.Widget) -> None:
        hero = tk.Frame(parent, bg="#10233d", padx=18, pady=14)
        hero.pack(fill=tk.X)

        left = tk.Frame(hero, bg="#10233d")
        left.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        tk.Label(
            left,
            text="Windows Desktop",
            bg="#1d3a5b",
            fg="#cfe4ff",
            font=("Segoe UI", 8, "bold"),
            padx=10,
            pady=4,
        ).pack(anchor="w")

        tk.Label(
            left,
            text="PDF 转 Word",
            bg="#10233d",
            fg="#ffffff",
            font=("Microsoft YaHei UI", 22, "bold"),
        ).pack(anchor="w", pady=(8, 2))

        tk.Label(
            left,
            text="支持批量 PDF、指定输出目录和一键导出 Word。",
            bg="#10233d",
            fg="#b6cae6",
            font=("Microsoft YaHei UI", 10),
        ).pack(anchor="w")

    def _build_main_card(self, parent: tk.Widget) -> None:
        card = tk.Frame(parent, bg="#ffffff", padx=16, pady=14, highlightthickness=1, highlightbackground="#d9e6fb")
        card.pack(fill=tk.BOTH, expand=True, pady=(10, 0))

        self._build_summary_row(card)
        self._build_toolbar(card)
        self._build_output_section(card)
        self._build_file_table(card)
        self._build_footer(card)

    def _build_summary_row(self, parent: tk.Widget) -> None:
        summary = tk.Frame(parent, bg="#ffffff")
        summary.pack(fill=tk.X)

        self._create_stat_card(summary, "文件数量", self.file_count_text, "#edf4ff", "#2457a7").pack(
            side=tk.LEFT, fill=tk.X, expand=True
        )
        self._create_stat_card(summary, "输出位置", self.output_hint_text, "#effbf6", "#17865f").pack(
            side=tk.LEFT, fill=tk.X, expand=True, padx=10
        )
        self._create_stat_card(summary, "当前状态", self.status_card_text, "#fff6e8", "#b66a16").pack(
            side=tk.LEFT, fill=tk.X, expand=True
        )

    def _build_toolbar(self, parent: tk.Widget) -> None:
        toolbar = tk.Frame(parent, bg="#ffffff")
        toolbar.pack(fill=tk.X, pady=(12, 0))

        left = tk.Frame(toolbar, bg="#ffffff")
        left.pack(side=tk.LEFT)

        self._create_button(left, "添加 PDF", self.add_files, "#2f7df4", "#ffffff", "#1f6fe4").pack(side=tk.LEFT)
        self._create_button(left, "移除选中", self.remove_selected, "#e8f0ff", "#20436b", "#d8e7ff").pack(
            side=tk.LEFT, padx=8
        )
        self._create_button(left, "清空列表", self.clear_files, "#fff1f2", "#8f2846", "#ffe1e4").pack(side=tk.LEFT)

        quick_start = self._create_button(
            toolbar,
            "立即转换",
            self.start_conversion,
            "#2563eb",
            "#ffffff",
            "#1d4ed8",
        )
        quick_start.pack(side=tk.RIGHT)
        self.start_buttons.append(quick_start)

    def _build_output_section(self, parent: tk.Widget) -> None:
        section = tk.Frame(parent, bg="#f7faff", padx=14, pady=12, highlightthickness=1, highlightbackground="#dce8fb")
        section.pack(fill=tk.X, pady=(12, 0))

        header = tk.Frame(section, bg="#f7faff")
        header.pack(fill=tk.X)

        tk.Label(
            header,
            text="输出目录",
            bg="#f7faff",
            fg="#173456",
            font=("Microsoft YaHei UI", 10, "bold"),
        ).pack(side=tk.LEFT)

        tk.Label(
            header,
            text="转换后的 Word 会输出到这里",
            bg="#f7faff",
            fg="#5d7391",
            font=("Microsoft YaHei UI", 8),
        ).pack(side=tk.RIGHT)

        row = tk.Frame(section, bg="#f7faff")
        row.pack(fill=tk.X, pady=(8, 0))

        self.output_entry = tk.Entry(
            row,
            textvariable=self.output_dir,
            relief="flat",
            bd=0,
            bg="#ffffff",
            fg="#16324f",
            insertbackground="#16324f",
            font=("Consolas", 10),
        )
        self.output_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, ipady=9, padx=(0, 10))

        self._create_button(row, "选择目录", self.choose_output_dir, "#e8f0ff", "#20436b", "#d8e7ff").pack(side=tk.LEFT)
        self._create_button(row, "打开目录", self.open_output_dir, "#effbf6", "#167253", "#daf7ea").pack(
            side=tk.LEFT, padx=(8, 0)
        )

    def _build_file_table(self, parent: tk.Widget) -> None:
        section = tk.Frame(parent, bg="#ffffff")
        section.pack(fill=tk.BOTH, expand=True, pady=(12, 0))

        title_row = tk.Frame(section, bg="#ffffff")
        title_row.pack(fill=tk.X)

        tk.Label(
            title_row,
            text="待转换文件",
            bg="#ffffff",
            fg="#173456",
            font=("Microsoft YaHei UI", 11, "bold"),
        ).pack(side=tk.LEFT)

        tk.Label(
            title_row,
            text="支持批量处理，状态会实时更新。",
            bg="#ffffff",
            fg="#6d809b",
            font=("Microsoft YaHei UI", 8),
        ).pack(side=tk.RIGHT)

        table_wrap = tk.Frame(section, bg="#ffffff", highlightthickness=1, highlightbackground="#dce8fb")
        table_wrap.pack(fill=tk.BOTH, expand=True, pady=(8, 0))

        columns = ("name", "status", "output")
        self.tree = ttk.Treeview(table_wrap, columns=columns, show="headings")
        self.tree.heading("name", text="文件名")
        self.tree.heading("status", text="状态")
        self.tree.heading("output", text="输出路径")
        self.tree.column("name", width=280, anchor=tk.W)
        self.tree.column("status", width=120, anchor=tk.CENTER)
        self.tree.column("output", width=620, anchor=tk.W)
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        self.tree.tag_configure("pending", foreground="#9a6b00")
        self.tree.tag_configure("queued", foreground="#2457a7")
        self.tree.tag_configure("running", foreground="#0d9488")
        self.tree.tag_configure("success", foreground="#15803d")
        self.tree.tag_configure("error", foreground="#b42318")

        scrollbar = ttk.Scrollbar(table_wrap, orient=tk.VERTICAL, command=self.tree.yview)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        self.tree.configure(yscrollcommand=scrollbar.set)

    def _build_footer(self, parent: tk.Widget) -> None:
        footer = tk.Frame(parent, bg="#ffffff")
        footer.pack(fill=tk.X, pady=(10, 0))

        top = tk.Frame(footer, bg="#ffffff")
        top.pack(fill=tk.X)

        tk.Label(
            top,
            text="转换进度",
            bg="#ffffff",
            fg="#173456",
            font=("Microsoft YaHei UI", 10, "bold"),
        ).pack(side=tk.LEFT)

        tk.Label(
            top,
            textvariable=self.progress_text,
            bg="#ffffff",
            fg="#6d809b",
            font=("Microsoft YaHei UI", 9),
        ).pack(side=tk.RIGHT)

        self.progress = ttk.Progressbar(footer, mode="determinate", maximum=100, style="Accent.Horizontal.TProgressbar")
        self.progress.pack(fill=tk.X, pady=(6, 0))

    def _create_stat_card(
        self,
        parent: tk.Widget,
        title: str,
        text_var: tk.StringVar,
        bg: str,
        accent: str,
    ) -> tk.Frame:
        card = tk.Frame(parent, bg=bg, padx=12, pady=10, highlightthickness=1, highlightbackground=bg)
        card.configure(height=90)
        card.pack_propagate(False)

        tk.Label(card, text=title, bg=bg, fg=accent, font=("Microsoft YaHei UI", 9, "bold")).pack(anchor="w")
        tk.Label(
            card,
            textvariable=text_var,
            bg=bg,
            fg="#173456",
            font=("Microsoft YaHei UI", 10),
            wraplength=220,
            justify="left",
        ).pack(anchor="w", pady=(6, 0))
        return card

    def _create_button(
        self,
        parent: tk.Widget,
        text: str,
        command: object,
        bg: str,
        fg: str,
        active_bg: str,
        width: int | None = None,
        pady: int = 8,
    ) -> tk.Button:
        return tk.Button(
            parent,
            text=text,
            command=command,
            bg=bg,
            fg=fg,
            activebackground=active_bg,
            activeforeground=fg,
            relief="flat",
            bd=0,
            cursor="hand2",
            font=("Microsoft YaHei UI", 10, "bold"),
            padx=16,
            pady=pady,
            width=width,
            disabledforeground="#d7dde8",
        )

    def add_files(self) -> None:
        selected = filedialog.askopenfilenames(title="选择 PDF 文件", filetypes=[("PDF 文件", "*.pdf")])
        if not selected:
            return

        added_count = 0
        for raw_path in selected:
            path = Path(raw_path).resolve()
            if path in self.files:
                continue

            self.files.append(path)
            self.tree.insert(
                "",
                tk.END,
                iid=str(path),
                values=(path.name, "待转换", str(self._resolve_output_path(path))),
                tags=("pending",),
            )
            added_count += 1

        self.status_text.set("所选文件已存在。" if added_count == 0 else f"已添加 {added_count} 个 PDF 文件。")
        self._refresh_output_paths()
        self._update_summary()

    def remove_selected(self) -> None:
        if self.is_converting:
            return

        selected_items = list(self.tree.selection())
        if not selected_items:
            self.status_text.set("请先选中要移除的文件。")
            self._update_summary()
            return

        for item in selected_items:
            path = Path(item)
            if path in self.files:
                self.files.remove(path)
            self.tree.delete(item)

        self.status_text.set(f"已移除 {len(selected_items)} 个文件。")
        self._reset_progress()
        self._update_summary()

    def clear_files(self) -> None:
        if self.is_converting:
            return

        for item in self.tree.get_children():
            self.tree.delete(item)
        self.files.clear()
        self.status_text.set("文件列表已清空。")
        self._reset_progress()
        self._update_summary()

    def choose_output_dir(self) -> None:
        selected = filedialog.askdirectory(title="选择输出目录")
        if not selected:
            return

        self.output_dir.set(selected)
        self.status_text.set("输出目录已更新。")
        self._update_summary()

    def open_output_dir(self) -> None:
        output_dir = Path(self.output_dir.get().strip() or ".").expanduser()
        output_dir.mkdir(parents=True, exist_ok=True)

        try:
            os.startfile(str(output_dir))  # type: ignore[attr-defined]
        except AttributeError:
            subprocess.run(["explorer", str(output_dir)], check=False)

    def start_conversion(self) -> None:
        if self.is_converting:
            return

        if not self.files:
            messagebox.showwarning("提示", "请至少添加一个 PDF 文件。")
            return

        output_dir_value = self.output_dir.get().strip()
        if not output_dir_value:
            messagebox.showwarning("提示", "请先选择输出目录。")
            return

        output_dir = Path(output_dir_value).expanduser()
        self.is_converting = True
        self.completed_count = 0
        self.progress.configure(maximum=len(self.files), value=0)
        self._update_progress_text()
        self._set_start_buttons_state(tk.DISABLED)

        for path in self.files:
            self._update_tree_row(path, "排队中", self._resolve_output_path(path))

        self.status_text.set(f"正在转换，共 {len(self.files)} 个文件。")
        self._update_summary()
        worker = threading.Thread(target=self._run_conversion, args=(list(self.files), output_dir), daemon=True)
        worker.start()

    def _run_conversion(self, files: list[Path], output_dir: Path) -> None:
        for index, path in enumerate(files, start=1):
            self.event_queue.put(("status", (path, "转换中", self._resolve_output_path(path))))
            self.event_queue.put(("message", f"正在处理第 {index}/{len(files)} 个文件：{path.name}"))

            try:
                result = convert_pdf_to_docx(path, output_dir)
            except DependencyMissingError as exc:
                self.event_queue.put(("dependency_error", str(exc)))
                return
            except Exception as exc:  # noqa: BLE001
                result = ConversionResult(path, self._resolve_output_path(path), False, f"转换失败：{exc}")

            status = "成功" if result.success else "失败"
            detail = result.output if result.success else result.message
            self.event_queue.put(("status", (path, status, detail)))
            self.event_queue.put(("progress", None))

        self.event_queue.put(("done", None))

    def _process_events(self) -> None:
        while True:
            try:
                event_type, payload = self.event_queue.get_nowait()
            except queue.Empty:
                break

            if event_type == "status":
                path, status, output = payload
                self._update_tree_row(Path(path), status, output)
            elif event_type == "message":
                self.status_text.set(str(payload))
                self._update_summary()
            elif event_type == "progress":
                self.completed_count += 1
                self.progress.configure(value=self.completed_count)
                self._update_progress_text()
                self._update_summary()
            elif event_type == "dependency_error":
                self.is_converting = False
                self._set_start_buttons_state(tk.NORMAL)
                self.status_text.set("缺少转换依赖，请先安装 requirements.txt 中的依赖。")
                self._update_summary()
                messagebox.showerror("缺少依赖", str(payload))
            elif event_type == "done":
                self.is_converting = False
                self._set_start_buttons_state(tk.NORMAL)
                success_count = sum(1 for item in self.tree.get_children() if self.tree.item(item, "values")[1] == "成功")
                failed_count = len(self.files) - success_count
                self.status_text.set(f"转换完成：成功 {success_count} 个，失败 {failed_count} 个。")
                self._update_summary()
                messagebox.showinfo("完成", "PDF 转 Word 已处理完成。")

        self.root.after(120, self._process_events)

    def _set_start_buttons_state(self, state: str) -> None:
        for button in self.start_buttons:
            button.configure(state=state)

    def _update_tree_row(self, path: Path, status: str, output: str | Path) -> None:
        if not self.tree.exists(str(path)):
            return

        self.tree.item(str(path), values=(path.name, status, str(output)), tags=(self._status_tag(status),))

    def _status_tag(self, status: str) -> str:
        mapping = {
            "待转换": "pending",
            "排队中": "queued",
            "转换中": "running",
            "成功": "success",
            "失败": "error",
        }
        return mapping.get(status, "pending")

    def _on_output_dir_change(self, *_: object) -> None:
        self._refresh_output_paths()
        self._update_summary()

    def _refresh_output_paths(self) -> None:
        for path in self.files:
            current_values = self.tree.item(str(path), "values")
            status = current_values[1] if current_values else "待转换"
            self._update_tree_row(path, status, self._resolve_output_path(path))

    def _resolve_output_path(self, pdf_path: Path) -> Path:
        output_dir_value = self.output_dir.get().strip()
        target_dir = Path(output_dir_value).expanduser() if output_dir_value else pdf_path.parent / "output"
        return target_dir / f"{pdf_path.stem}.docx"

    def _update_summary(self) -> None:
        self.file_count_text.set(f"{len(self.files)} 个文件")
        self.output_hint_text.set(self._format_output_hint())
        self.status_card_text.set(self._format_status_card())
        self._update_progress_text()

    def _format_output_hint(self) -> str:
        output_dir = self.output_dir.get().strip()
        if not output_dir:
            return "未设置"

        text = str(Path(output_dir).expanduser())
        return f"...{text[-28:]}" if len(text) > 28 else text

    def _format_status_card(self) -> str:
        if self.is_converting:
            return f"转换中 {self.completed_count}/{len(self.files)}"

        if not self.files:
            return "等待添加文件"

        if self.completed_count == 0:
            return "就绪"

        success_count = sum(1 for item in self.tree.get_children() if self.tree.item(item, "values")[1] == "成功")
        failed_count = len(self.files) - success_count
        return f"完成 {success_count} 成功 / {failed_count} 失败"

    def _update_progress_text(self) -> None:
        total = len(self.files)
        self.progress_text.set(f"{self.completed_count} / {total}")

    def _reset_progress(self) -> None:
        self.completed_count = 0
        self.progress.configure(value=0, maximum=max(len(self.files), 1))
        self._update_progress_text()


def main() -> None:
    root = tk.Tk()
    PdfToWordApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
