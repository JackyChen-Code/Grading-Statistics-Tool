import os
import threading
import queue
from datetime import datetime
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

from grader import (
    process_data_folder,
    list_xlsx_in_folder,
    read_and_standardize_xlsx,
    compute_public_eligible_courses,
)


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Grading 统分整理工具")
        self.geometry("920x760")
        self.minsize(820, 620)

        self.q: queue.Queue = queue.Queue()
        self.worker_thread: threading.Thread | None = None
        self.course_items: list[tuple[str, str]] = []
        self.course_check_vars: dict[str, tk.BooleanVar] = {}

        self._build_ui()
        self.after(100, self._poll_queue)

    def _build_ui(self):
        style = ttk.Style(self)
        # 尽量用系统默认主题（Windows 上通常也比较好看）
        try:
            style.theme_use("vista")
        except Exception:
            pass

        title = ttk.Label(self, text="成绩统分整理工具", font=("微软雅黑", 18, "bold"))
        title.pack(pady=(16, 8))

        main = ttk.Frame(self)
        main.pack(fill="both", expand=True, padx=16, pady=10)

        # 输入区
        frm_input = ttk.LabelFrame(main, text="配置", padding=12)
        frm_input.pack(fill="x")

        ttk.Label(frm_input, text="Data 文件夹：").grid(row=0, column=0, sticky="w")
        self.var_data = tk.StringVar(value=self._default_data_dir())
        ent_data = ttk.Entry(frm_input, textvariable=self.var_data)
        ent_data.grid(row=0, column=1, sticky="ew", padx=8)
        frm_input.columnconfigure(1, weight=1)
        ttk.Button(frm_input, text="选择...", command=self._choose_data_dir).grid(row=0, column=2, padx=(8, 0))

        ttk.Label(frm_input, text="输出文件：").grid(row=1, column=0, sticky="w", pady=(10, 0))
        self.var_out = tk.StringVar(value=self._default_output_path())
        ent_out = ttk.Entry(frm_input, textvariable=self.var_out)
        ent_out.grid(row=1, column=1, sticky="ew", padx=8, pady=(10, 0))
        ttk.Button(frm_input, text="导出到...", command=self._choose_output_path).grid(row=1, column=2, padx=(8, 0), pady=(10, 0))

        # 选项区
        frm_opt = ttk.LabelFrame(main, text="选项", padding=12)
        frm_opt.pack(fill="x", pady=(12, 0))

        self.var_detail = tk.BooleanVar(value=True)
        chk_detail = ttk.Checkbutton(
            frm_opt,
            text="按共同课程展开表头（英语/日语合并）",
            variable=self.var_detail,
        )
        chk_detail.grid(row=0, column=0, sticky="w")

        ttk.Label(frm_opt, text="排名依据：").grid(row=1, column=0, sticky="w", pady=(10, 0))
        self.var_rank_by = tk.StringVar(value="全体")
        cmb = ttk.Combobox(
            frm_opt,
            textvariable=self.var_rank_by,
            values=["班级名称", "专业名称", "全体"],
            state="readonly",
            width=18,
        )
        cmb.grid(row=1, column=1, sticky="w", padx=(10, 0), pady=(10, 0))

        ttk.Button(frm_opt, text="刷新共同课程预览", command=self._refresh_course_preview).grid(
            row=1, column=2, sticky="w", padx=(16, 0), pady=(10, 0)
        )

        # 共同课程预览区（可勾选）
        frm_preview = ttk.LabelFrame(main, text="本次识别到的共同课程列表", padding=12)
        frm_preview.pack(fill="both", expand=True, pady=(12, 0))
        self.lbl_preview_summary = ttk.Label(frm_preview, text="正在加载...")
        self.lbl_preview_summary.pack(anchor="w", pady=(0, 6))

        list_wrap = ttk.Frame(frm_preview)
        list_wrap.pack(fill="both", expand=True)

        self.course_canvas = tk.Canvas(list_wrap, borderwidth=0, highlightthickness=0)
        self.course_canvas.pack(side="left", fill="both", expand=True)
        sb = ttk.Scrollbar(list_wrap, orient="vertical", command=self.course_canvas.yview)
        sb.pack(side="right", fill="y")
        self.course_canvas.configure(yscrollcommand=sb.set)

        self.course_frame = ttk.Frame(self.course_canvas)
        self.course_window = self.course_canvas.create_window((0, 0), window=self.course_frame, anchor="nw")

        def _on_course_frame_configure(_event):
            self.course_canvas.configure(scrollregion=self.course_canvas.bbox("all"))

        def _on_course_canvas_configure(event):
            self.course_canvas.itemconfigure(self.course_window, width=event.width)

        self.course_frame.bind("<Configure>", _on_course_frame_configure)
        self.course_canvas.bind("<Configure>", _on_course_canvas_configure)

        def _on_mousewheel(event):
            # Windows: event.delta 每次通常为 ±120
            delta = event.delta
            if delta == 0:
                return
            step = -1 if delta > 0 else 1
            self.course_canvas.yview_scroll(step, "units")

        def _on_linux_scroll_up(_event):
            self.course_canvas.yview_scroll(-1, "units")

        def _on_linux_scroll_down(_event):
            self.course_canvas.yview_scroll(1, "units")

        # 鼠标在课程列表区域内时，滚轮可以直接滚动
        self.course_canvas.bind("<MouseWheel>", _on_mousewheel)
        self.course_frame.bind("<MouseWheel>", _on_mousewheel)
        # 兼容部分 Linux 桌面环境
        self.course_canvas.bind("<Button-4>", _on_linux_scroll_up)
        self.course_canvas.bind("<Button-5>", _on_linux_scroll_down)
        self.course_frame.bind("<Button-4>", _on_linux_scroll_up)
        self.course_frame.bind("<Button-5>", _on_linux_scroll_down)

        action_row = ttk.Frame(frm_preview)
        action_row.pack(fill="x", pady=(6, 0))
        ttk.Button(action_row, text="全选", command=self._select_all_courses).pack(side="left")
        ttk.Button(action_row, text="清空", command=self._clear_all_courses).pack(side="left", padx=(8, 0))

        # 操作区
        frm_action = ttk.Frame(main)
        frm_action.pack(fill="x", pady=(14, 0))

        self.btn_start = ttk.Button(frm_action, text="开始统分", command=self._start)
        self.btn_start.pack(side="left")

        self.progress = ttk.Progressbar(frm_action, mode="determinate", maximum=100)
        self.progress.pack(side="left", fill="x", expand=True, padx=16)

        self.btn_stop = ttk.Button(frm_action, text="停止", command=self._stop, state="disabled")
        self.btn_stop.pack(side="right")

        # 日志区
        frm_log = ttk.LabelFrame(main, text="运行日志", padding=12)
        frm_log.pack(fill="both", expand=True, pady=(12, 0))

        self.txt = tk.Text(frm_log, height=8)
        self.txt.pack(fill="both", expand=True)
        self.txt.configure(state="disabled")

        # 说明
        footer = ttk.Label(main, text="提示：会读取 Data 目录内所有 .xlsx 文件并生成“统分表”。", foreground="#666")
        footer.pack(anchor="w", pady=(6, 0))

        # 首次打开就尝试加载一次预览
        self._refresh_course_preview()

    def _default_data_dir(self) -> str:
        base = os.path.dirname(os.path.abspath(__file__))
        return os.path.join(base, "Data")

    def _default_output_dir(self) -> str:
        base = os.path.dirname(os.path.abspath(__file__))
        return os.path.join(base, "Output")

    def _default_output_path(self) -> str:
        base = os.path.dirname(os.path.abspath(__file__))
        ts = datetime.now().strftime("%Y%m%d_%H%M")
        out_dir = self._default_output_dir()
        os.makedirs(out_dir, exist_ok=True)
        return os.path.join(out_dir, f"统分表_{ts}.xlsx")

    def _choose_data_dir(self):
        d = filedialog.askdirectory(title="选择 Data 文件夹")
        if d:
            self.var_data.set(d)
            self._refresh_course_preview()

    def _choose_output_path(self):
        base = self.var_out.get().strip() or self._default_output_dir()
        file_path = filedialog.asksaveasfilename(
            title="选择输出文件位置",
            initialdir=base,
            defaultextension=".xlsx",
            filetypes=[("Excel 文件", "*.xlsx")],
            initialfile=self._default_output_filename(),
        )
        if file_path:
            self.var_out.set(file_path)

    def _default_output_filename(self) -> str:
        ts = datetime.now().strftime("%Y%m%d_%H%M")
        return f"统分表_{ts}.xlsx"

    def _append_log(self, msg: str):
        self.txt.configure(state="normal")
        self.txt.insert("end", msg + "\n")
        self.txt.see("end")
        self.txt.configure(state="disabled")

    def _select_all_courses(self):
        for v in self.course_check_vars.values():
            v.set(True)

    def _clear_all_courses(self):
        for v in self.course_check_vars.values():
            v.set(False)

    def _get_selected_course_keys(self) -> list[str]:
        return [k for k, v in self.course_check_vars.items() if bool(v.get())]

    def _render_course_list(self, summary_text: str, items: list[tuple[str, str]], preselected_keys: set[str] | None = None):
        self.lbl_preview_summary.config(text=summary_text)
        self.course_items = items
        preselected_keys = preselected_keys or set()
        self.course_check_vars = {}

        for child in self.course_frame.winfo_children():
            child.destroy()

        if not items:
            return

        has_preselected = False
        for i, (k, label) in enumerate(items, start=1):
            checked = (k in preselected_keys) if preselected_keys else True
            if checked:
                has_preselected = True
            var = tk.BooleanVar(value=checked)
            self.course_check_vars[k] = var
            cb = ttk.Checkbutton(
                self.course_frame,
                text=f"{i:02d}. {label}",
                variable=var,
            )
            cb.pack(anchor="w", fill="x", pady=1)

        # 若有历史选择但一个都没匹配上，回退全选
        if preselected_keys and not has_preselected:
            self._select_all_courses()

    def _refresh_course_preview(self):
        data_dir = self.var_data.get().strip()
        if not os.path.isdir(data_dir):
            self._render_course_list("Data 文件夹不存在。", [])
            return

        try:
            xlsx_files = list_xlsx_in_folder(data_dir)
            if not xlsx_files:
                self._render_course_list("未找到可用的 .xlsx 输入文件。", [])
                return

            # 尝试保留当前已选项
            old_selected = set(self._get_selected_course_keys()) if self.course_items else set()

            # 汇总所有输入文件识别出的共同课程（去重后展示）
            merged: dict[str, str] = {}
            valid_file_count = 0
            for path in xlsx_files:
                try:
                    df = read_and_standardize_xlsx(path)
                except Exception:
                    continue
                valid_file_count += 1
                course_meta = compute_public_eligible_courses(df, public_type_codes=None, progress_log=None)
                for c in course_meta:
                    key = str(c.课程代码)
                    label = f"{c.课程名称}（学分{c.学分:g}）"
                    merged[key] = label

            items = sorted(merged.items(), key=lambda x: x[0])
            summary = f"共识别 {len(items)} 门共同课程（来自 {valid_file_count} 个输入文件）"
            self._render_course_list(summary, items, old_selected)
        except Exception as e:
            self._render_course_list(f"共同课程预览失败：{e}", [])

    def _start(self):
        if self.worker_thread and self.worker_thread.is_alive():
            return

        data_dir = self.var_data.get().strip()
        out_path = self.var_out.get().strip()
        rank_by = self.var_rank_by.get().strip()
        include_detail = bool(self.var_detail.get())

        if not os.path.isdir(data_dir):
            messagebox.showerror("错误", "Data 文件夹不存在，请先选择正确路径。")
            return
        if not out_path.lower().endswith(".xlsx"):
            messagebox.showerror("错误", "输出文件必须是 .xlsx")
            return

        self.btn_start.configure(state="disabled")
        self.btn_stop.configure(state="normal")
        self.progress["value"] = 0
        self._append_log("开始运行...\n")
        self._refresh_course_preview()
        selected_course_keys = self._get_selected_course_keys()
        if not selected_course_keys:
            self.btn_start.configure(state="normal")
            self.btn_stop.configure(state="disabled")
            messagebox.showerror("错误", "请至少选择一门共同课程再开始统分。")
            return

        stop_flag = {"stop": False}

        def progress(i: int, total: int, text: str):
            if stop_flag["stop"]:
                return
            # i 从 0 开始，尽量映射到 0~100
            val = 0 if total <= 0 else int((i / total) * 100)
            self.q.put(("progress", val, text))

        def log(msg: str):
            if stop_flag["stop"]:
                return
            self.q.put(("log", msg))

        def worker():
            try:
                process_data_folder(
                    data_folder=data_dir,
                    output_path=out_path,
                    rank_by=rank_by,
                    include_course_detail=include_detail,
                    selected_course_keys=selected_course_keys,
                    progress_callback=lambda i, total, text: progress(i, total, text),
                    log_callback=log,
                )
                self.q.put(("done", out_path))
            except Exception as e:
                self.q.put(("error", str(e)))

        self.worker_thread = threading.Thread(target=worker, daemon=True)
        self.worker_thread.start()

        self.stop_flag = stop_flag

    def _stop(self):
        # 当前实现为“尽力停止”（计算本身是同步 CPU 操作，无法中途强杀到任何安全点）
        if hasattr(self, "stop_flag"):
            self.stop_flag["stop"] = True
        self.btn_stop.configure(state="disabled")
        self._append_log("停止请求已发出（可能需要等计算结束）。\n")

    def _poll_queue(self):
        try:
            while True:
                item = self.q.get_nowait()
                kind = item[0]
                if kind == "progress":
                    _, val, text = item
                    self.progress["value"] = max(0, min(100, val))
                    if text:
                        self._append_log(text)
                elif kind == "log":
                    _, msg = item
                    if msg:
                        self._append_log(msg)
                elif kind == "done":
                    _, out_path = item
                    self.progress["value"] = 100
                    self.btn_start.configure(state="normal")
                    self.btn_stop.configure(state="disabled")
                    self._append_log(f"完成！输出：{out_path}")
                    messagebox.showinfo("完成", f"统分表已生成：\n{out_path}")
                elif kind == "error":
                    _, err = item
                    self.btn_start.configure(state="normal")
                    self.btn_stop.configure(state="disabled")
                    self._append_log("运行失败：" + err)
                    messagebox.showerror("错误", err)
        except queue.Empty:
            pass

        self.after(100, self._poll_queue)


def main():
    app = App()
    app.mainloop()


if __name__ == "__main__":
    main()

