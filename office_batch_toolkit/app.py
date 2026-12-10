"""办公批量小工具箱主程序入口（Tkinter 三页签界面）。

离线运行，不上传任何文件。
支持：
- Excel 工具：按列拆分 (F-01)、多表合并 (F-02)
- PDF 工具：PDF 合并 (F-03)、PDF 拆分 (F-04)
- 文件与图片：批量重命名 (F-05)、图片批量压缩改尺寸 (F-06)
"""

from __future__ import annotations

import ctypes
import ctypes.wintypes
import os
import queue
import sys
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from typing import Any, Callable, Optional

if __package__ in (None, ""):
    _parent_dir = str(Path(__file__).resolve().parent.parent)
    if _parent_dir not in sys.path:
        sys.path.insert(0, _parent_dir)

from office_batch_toolkit import __app_name__, __version__
from office_batch_toolkit.common import format_bytes
from office_batch_toolkit.excel_tools import (
    SUPPORTED_MERGE_EXTS,
    SUPPORTED_SPLIT_EXTS,
    get_excel_columns,
    get_excel_sheets,
    merge_excels,
    split_excel,
)
from office_batch_toolkit.file_tools import (
    MAX_BATCH_IMAGES,
    SUPPORTED_IMAGE_EXTS,
    apply_rename,
    find_rename_conflicts,
    find_rename_warnings,
    inspect_image_limits,
    plan_rename,
    recover_crashed_renames,
    resize_images,
    undo_rename,
)
from office_batch_toolkit.pdf_tools import inspect_pdf, merge_pdfs, split_pdf

# Windows 原生文件拖拽常量
WM_DROPFILES = 0x0233
WM_COPYGLOBALDATA = 0x0049
GWLP_WNDPROC = -4
GA_ROOT = 2
MSGFLT_ALLOW = 1


def _resource_path(relative_path: str) -> Path:
    """兼容源码运行与 PyInstaller 单文件打包的资源路径定位。"""
    base = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent.parent))
    return base / relative_path


def _open_path_in_explorer(path_str: str) -> None:
    if not path_str or not os.path.exists(path_str):
        messagebox.showwarning("提示", "路径不存在，无法打开。")
        return
    try:
        os.startfile(path_str)  # type: ignore[attr-defined]
    except Exception:
        messagebox.showwarning("提示", f"无法自动打开路径，请手动前往：\n{path_str}")


def _acquire_single_instance_mutex() -> Any:
    """在 Windows 上通过命名互斥量阻止同时运行多个实例，防止并发原地改名与输出目录竞态。"""
    if sys.platform != "win32":
        return None
    try:
        kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
        kernel32.CreateMutexW.argtypes = [ctypes.c_void_p, ctypes.wintypes.BOOL, ctypes.c_wchar_p]
        kernel32.CreateMutexW.restype = ctypes.wintypes.HANDLE
        kernel32.CloseHandle.argtypes = [ctypes.wintypes.HANDLE]
        kernel32.CloseHandle.restype = ctypes.wintypes.BOOL

        handle = kernel32.CreateMutexW(None, False, "Local\\OfficeBatchToolkit_SingleInstance")
        if not handle:
            return None
        if ctypes.get_last_error() == 183:  # ERROR_ALREADY_EXISTS
            kernel32.CloseHandle(handle)
            return False
        return (kernel32, handle)
    except Exception:
        return None


def _release_single_instance_mutex(mutex_obj: Any) -> None:
    if isinstance(mutex_obj, tuple) and len(mutex_obj) == 2:
        kernel32, handle = mutex_obj
        try:
            kernel32.CloseHandle(handle)
        except Exception:
            pass


def _enable_high_dpi() -> None:
    if sys.platform != "win32":
        return
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        try:
            ctypes.windll.user32.SetProcessDPIAware()
        except Exception:
            pass


class _WindowsDropHook:
    """零依赖 Windows 原生拖入文件支持（通过 WM_DROPFILES 钩子，线程/重入安全）。"""

    def __init__(self, root: tk.Tk, msg_queue: "queue.Queue[tuple[str, Any]]") -> None:
        self._root = root
        self._msg_queue = msg_queue
        self._orig_wndproc = None
        self._new_wndproc = None
        self._set_wnd_proc = None
        self._shell32 = None
        self._hwnd = 0

    def install(self) -> None:
        if sys.platform != "win32":
            return
        try:
            self._root.update_idletasks()
            user32 = ctypes.WinDLL("user32", use_last_error=True)
            shell32 = ctypes.WinDLL("shell32", use_last_error=True)
            self._shell32 = shell32

            is_64 = ctypes.sizeof(ctypes.c_void_p) == 8
            LRESULT = ctypes.c_longlong if is_64 else ctypes.c_long
            WPARAM = ctypes.c_ulonglong if is_64 else ctypes.c_uint
            LPARAM = ctypes.c_longlong if is_64 else ctypes.c_long
            WNDPROC = ctypes.WINFUNCTYPE(LRESULT, ctypes.wintypes.HWND, ctypes.c_uint, WPARAM, LPARAM)

            # 使用 GetAncestor(GA_ROOT) 获取真正的 64 位顶层窗口句柄，避免 GetParent 32 位截断
            get_ancestor = user32.GetAncestor
            get_ancestor.argtypes = [ctypes.wintypes.HWND, ctypes.c_uint]
            get_ancestor.restype = ctypes.wintypes.HWND

            raw_id = self._root.winfo_id()
            hwnd = get_ancestor(raw_id, GA_ROOT) or raw_id
            if not hwnd:
                return
            self._hwnd = int(hwnd)

            get_wnd_proc = user32.GetWindowLongPtrW if is_64 else user32.GetWindowLongW
            set_wnd_proc = user32.SetWindowLongPtrW if is_64 else user32.SetWindowLongW
            call_wnd_proc = user32.CallWindowProcW

            get_wnd_proc.restype = ctypes.c_void_p
            get_wnd_proc.argtypes = [ctypes.wintypes.HWND, ctypes.c_int]
            set_wnd_proc.restype = ctypes.c_void_p
            set_wnd_proc.argtypes = [ctypes.wintypes.HWND, ctypes.c_int, ctypes.c_void_p]
            call_wnd_proc.restype = LRESULT
            call_wnd_proc.argtypes = [
                ctypes.c_void_p,
                ctypes.wintypes.HWND,
                ctypes.c_uint,
                WPARAM,
                LPARAM,
            ]

            shell32.DragAcceptFiles.argtypes = [ctypes.wintypes.HWND, ctypes.wintypes.BOOL]
            shell32.DragAcceptFiles.restype = None
            shell32.DragQueryFileW.argtypes = [
                ctypes.c_void_p,
                ctypes.c_uint,
                ctypes.c_void_p,
                ctypes.c_uint,
            ]
            shell32.DragQueryFileW.restype = ctypes.c_uint
            shell32.DragFinish.argtypes = [ctypes.c_void_p]
            shell32.DragFinish.restype = None

            # 允许低/同权限资源管理器向本窗口发送拖拽消息（UIPI 兼容）
            try:
                change_filter = user32.ChangeWindowMessageFilterEx
                change_filter.argtypes = [
                    ctypes.wintypes.HWND,
                    ctypes.c_uint,
                    ctypes.wintypes.DWORD,
                    ctypes.c_void_p,
                ]
                change_filter.restype = ctypes.wintypes.BOOL
                change_filter(self._hwnd, WM_DROPFILES, MSGFLT_ALLOW, None)
                change_filter(self._hwnd, WM_COPYGLOBALDATA, MSGFLT_ALLOW, None)
            except Exception:
                pass

            orig_proc = get_wnd_proc(self._hwnd, GWLP_WNDPROC)
            if not orig_proc:
                self._hwnd = 0
                return
            self._orig_wndproc = orig_proc
            self._set_wnd_proc = set_wnd_proc

            shell32.DragAcceptFiles(self._hwnd, True)

            def _wndproc(h: int, msg: int, wparam: int, lparam: int) -> int:
                if msg == WM_DROPFILES:
                    hdrop = ctypes.c_void_p(wparam)
                    dropped: list[str] = []
                    try:
                        count = shell32.DragQueryFileW(hdrop, 0xFFFFFFFF, None, 0)
                        for i in range(count):
                            length = shell32.DragQueryFileW(hdrop, i, None, 0)
                            if length > 0:
                                buf = ctypes.create_unicode_buffer(length + 1)
                                shell32.DragQueryFileW(hdrop, i, ctypes.byref(buf), length + 1)
                                if buf.value:
                                    dropped.append(buf.value)
                    except Exception:
                        pass
                    finally:
                        try:
                            shell32.DragFinish(hdrop)
                        except Exception:
                            pass
                    # 严禁在 WndProc 回调中重入调用 Tcl/Tk（如 root.after），改为投入消息队列由主循环消费
                    if dropped:
                        self._msg_queue.put(("dropped_files", dropped))
                    return 0
                return call_wnd_proc(orig_proc, h, msg, wparam, lparam)

            self._new_wndproc = WNDPROC(_wndproc)
            set_wnd_proc(self._hwnd, GWLP_WNDPROC, ctypes.cast(self._new_wndproc, ctypes.c_void_p))
        except Exception:
            # 拖拽增强失败时静默降级，不影响主功能
            self.uninstall()

    def uninstall(self) -> None:
        """恢复原始窗口过程并撤销拖拽注册，避免窗口销毁时泄漏或崩溃。"""
        if sys.platform != "win32":
            return
        hwnd = self._hwnd
        orig_proc = self._orig_wndproc
        set_wnd_proc = self._set_wnd_proc
        shell32 = self._shell32
        self._hwnd = 0
        self._orig_wndproc = None
        self._set_wnd_proc = None
        self._shell32 = None
        if hwnd:
            try:
                if orig_proc and set_wnd_proc is not None:
                    set_wnd_proc(hwnd, GWLP_WNDPROC, ctypes.c_void_p(orig_proc))
            except Exception:
                pass
            try:
                if shell32 is not None:
                    shell32.DragAcceptFiles(hwnd, False)
            except Exception:
                pass
        self._new_wndproc = None


def _collect_files_with_skipped(
    paths: list[str], allowed_exts: Optional[set[str]] = None
) -> tuple[list[str], int]:
    """递归展开传入的文件与文件夹路径，返回 (去重保序的文件路径列表, 被扩展名过滤掉的文件数)。"""
    collected: list[str] = []
    seen: set[str] = set()
    skipped = 0
    for raw in paths:
        p = Path(raw)
        if not p.exists():
            continue
        if p.is_dir():
            for child in sorted(p.rglob("*"), key=lambda x: str(x).lower()):
                if not child.is_file():
                    continue
                if allowed_exts is not None and child.suffix.lower() not in allowed_exts:
                    skipped += 1
                    continue
                key = str(child.resolve()).lower()
                if key not in seen:
                    seen.add(key)
                    collected.append(str(child.resolve()))
        elif p.is_file():
            if allowed_exts is not None and p.suffix.lower() not in allowed_exts:
                skipped += 1
                continue
            key = str(p.resolve()).lower()
            if key not in seen:
                seen.add(key)
                collected.append(str(p.resolve()))
    return collected, skipped


def _collect_files_from_paths(paths: list[str], allowed_exts: Optional[set[str]] = None) -> list[str]:
    """递归展开传入的文件与文件夹路径，返回去重保序的文件路径列表。"""
    collected, _ = _collect_files_with_skipped(paths, allowed_exts=allowed_exts)
    return collected


class OfficeBatchApp:
    """办公批量小工具箱 Tkinter 主应用。"""

    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title(__app_name__)
        self.root.geometry("920x640")
        self.root.minsize(840, 580)
        self._center_window(920, 640)
        self._load_icon()
        self._setup_styles()

        # 后台任务状态
        self._worker_thread: Optional[threading.Thread] = None
        self._cancel_event: Optional[threading.Event] = None
        self._msg_queue: queue.Queue[tuple[str, Any]] = queue.Queue()
        self._is_running = False
        self._active_task_kind = ""
        self._active_rename_in_place = False
        self._close_after_task = False
        self._is_closing = False
        self._excel_meta_seq = 0
        self._pdf_inspect_seq = 0

        # 状态数据
        self.excel_files: list[str] = []
        self.pdf_files: list[str] = []
        self.pdf_page_cache: dict[str, tuple[Optional[int], Optional[str]]] = {}
        self.rename_files: list[str] = []
        self.rename_plan: list[tuple[str, str]] = []
        self.rename_preview_valid = False
        self.image_files: list[str] = []

        self._build_ui()
        self.root.protocol("WM_DELETE_WINDOW", self._on_close_window)
        self._drop_hook = _WindowsDropHook(self.root, self._msg_queue)
        self._drop_hook.install()
        self.root.after(60, self._poll_queue)

    def _center_window(self, width: int, height: int) -> None:
        self.root.update_idletasks()
        sw = self.root.winfo_screenwidth()
        sh = self.root.winfo_screenheight()
        x = max(0, (sw - width) // 2)
        y = max(0, (sh - height) // 2)
        self.root.geometry(f"{width}x{height}+{x}+{y}")

    def _load_icon(self) -> None:
        icon_path = _resource_path("assets/icon.ico")
        if icon_path.exists():
            try:
                self.root.iconbitmap(str(icon_path))
            except Exception:
                pass

    def _setup_styles(self) -> None:
        style = ttk.Style(self.root)
        available = style.theme_names()
        if "vista" in available:
            style.theme_use("vista")
        elif "clam" in available:
            style.theme_use("clam")

        bg = "#F4F7F6"
        accent = "#0F766E"
        self.root.configure(bg=bg)

        default_font = ("Microsoft YaHei UI", 9)
        bold_font = ("Microsoft YaHei UI", 9, "bold")
        title_font = ("Microsoft YaHei UI", 11, "bold")
        small_font = ("Microsoft YaHei UI", 8)

        self.root.option_add("*Font", default_font)
        style.configure("TFrame", background=bg)
        style.configure("Card.TLabelframe", background="#FFFFFF", padding=10)
        style.configure("Card.TLabelframe.Label", font=bold_font, foreground="#134E4A")
        style.configure("TLabel", background=bg, font=default_font)
        style.configure("Hint.TLabel", background=bg, foreground="#52606D", font=small_font)
        style.configure("Header.TLabel", background="#0F766E", foreground="#FFFFFF", font=title_font)
        style.configure("Footer.TLabel", background="#E6F4F1", foreground="#115E59", font=small_font)
        style.configure("Accent.TButton", font=bold_font, padding=(14, 6))
        style.configure("TNotebook.Tab", padding=(16, 7), font=bold_font)
        style.configure("Treeview", rowheight=24, font=default_font)
        style.configure("Treeview.Heading", font=bold_font)

        self._accent_color = accent

    def _build_ui(self) -> None:
        # 顶部精简标题栏
        header = tk.Frame(self.root, bg="#0F766E", height=44)
        header.pack(fill="x", side="top")
        header.pack_propagate(False)

        tk.Label(
            header,
            text=f"  {__app_name__}",
            bg="#0F766E",
            fg="#FFFFFF",
            font=("Microsoft YaHei UI", 11, "bold"),
        ).pack(side="left", padx=8)
        tk.Label(
            header,
            text=f"V{__version__} · Windows 离线版（支持直接拖入文件或文件夹）",
            bg="#0F766E",
            fg="#CCFBF1",
            font=("Microsoft YaHei UI", 8),
        ).pack(side="right", padx=14)

        # 中部三页签容器
        main_frame = ttk.Frame(self.root, padding=(10, 8, 10, 6))
        main_frame.pack(fill="both", expand=True)

        self.notebook = ttk.Notebook(main_frame)
        self.notebook.pack(fill="both", expand=True)

        self.tab_excel = ttk.Frame(self.notebook, padding=8)
        self.tab_pdf = ttk.Frame(self.notebook, padding=8)
        self.tab_file = ttk.Frame(self.notebook, padding=8)

        self.notebook.add(self.tab_excel, text="  Excel 工具  ")
        self.notebook.add(self.tab_pdf, text="  PDF 工具  ")
        self.notebook.add(self.tab_file, text="  文件与图片  ")

        self._build_excel_tab()
        self._build_pdf_tab()
        self._build_file_tab()

        # 底部固定离线卖点提示栏
        footer = tk.Frame(self.root, bg="#E6F4F1", height=28)
        footer.pack(fill="x", side="bottom")
        footer.pack_propagate(False)
        tk.Label(
            footer,
            text="● 本工具离线运行，不上传任何文件。",
            bg="#E6F4F1",
            fg="#115E59",
            font=("Microsoft YaHei UI", 9, "bold"),
        ).pack(side="left", padx=14)
        tk.Label(
            footer,
            text="源文件只读保护 · 输出自动防覆盖",
            bg="#E6F4F1",
            fg="#52606D",
            font=("Microsoft YaHei UI", 8),
        ).pack(side="right", padx=14)

    # ------------------------------------------------------------------
    # 通用组件构建：输出目录行 + 底部进度/操作栏
    # ------------------------------------------------------------------
    def _build_out_dir_row(
        self, parent: ttk.Frame, var: tk.StringVar
    ) -> tuple[ttk.Frame, ttk.Entry, ttk.Button, ttk.Button]:
        row = ttk.Frame(parent)
        row.pack(fill="x", pady=(6, 0))
        ttk.Label(row, text="输出文件夹：").pack(side="left")
        entry = ttk.Entry(row, textvariable=var)
        entry.pack(side="left", fill="x", expand=True, padx=(4, 6))

        def _browse() -> None:
            chosen = filedialog.askdirectory(title="选择输出文件夹")
            if chosen:
                var.set(chosen)

        def _reset() -> None:
            var.set("")

        btn_browse = ttk.Button(row, text="选择目录", command=_browse)
        btn_browse.pack(side="left", padx=(0, 4))
        btn_reset = ttk.Button(row, text="默认位置", command=_reset)
        btn_reset.pack(side="left")
        ttk.Label(row, text="（留空则在源文件同级自动建 output_时间戳）", style="Hint.TLabel").pack(
            side="left", padx=(6, 0)
        )
        return row, entry, btn_browse, btn_reset

    def _build_action_bar(
        self,
        parent: ttk.Frame,
        start_text: str,
        start_cmd: Callable[[], None],
        extra_left_btn: Optional[tuple[str, Callable[[], None]]] = None,
    ) -> dict[str, Any]:
        bar = ttk.Frame(parent)
        bar.pack(fill="x", side="bottom", pady=(8, 0))

        top_row = ttk.Frame(bar)
        top_row.pack(fill="x")

        extra_btn = None
        if extra_left_btn is not None:
            extra_btn = ttk.Button(top_row, text=extra_left_btn[0], command=extra_left_btn[1], style="Accent.TButton")
            extra_btn.pack(side="left", padx=(0, 8))

        start_btn = ttk.Button(top_row, text=start_text, command=start_cmd, style="Accent.TButton")
        start_btn.pack(side="left", padx=(0, 8))

        cancel_btn = ttk.Button(top_row, text="取消", command=self._request_cancel, state="disabled")
        cancel_btn.pack(side="left")

        status_var = tk.StringVar(value="就绪：请选择文件 → 确认参数 → 点击开始")
        status_lbl = ttk.Label(top_row, textvariable=status_var, style="Hint.TLabel")
        status_lbl.pack(side="left", padx=(14, 0), fill="x", expand=True)

        pbar = ttk.Progressbar(bar, mode="determinate", maximum=100, value=0)
        pbar.pack(fill="x", pady=(6, 0))

        return {
            "extra_btn": extra_btn,
            "start_btn": start_btn,
            "cancel_btn": cancel_btn,
            "status_var": status_var,
            "pbar": pbar,
        }

    # ------------------------------------------------------------------
    # 页签 1：Excel 工具 (F-01, F-02)
    # ------------------------------------------------------------------
    def _build_excel_tab(self) -> None:
        mode_bar = ttk.Frame(self.tab_excel)
        mode_bar.pack(fill="x", pady=(0, 6))

        self.excel_mode_var = tk.StringVar(value="split")
        ttk.Label(mode_bar, text="功能模式：").pack(side="left")
        ttk.Radiobutton(
            mode_bar,
            text="按列拆分（工资表/部门表拆分）",
            variable=self.excel_mode_var,
            value="split",
            command=self._on_excel_mode_change,
        ).pack(side="left", padx=(4, 16))
        ttk.Radiobutton(
            mode_bar,
            text="多表合并（同表头纵向汇总）",
            variable=self.excel_mode_var,
            value="merge",
            command=self._on_excel_mode_change,
        ).pack(side="left")

        # 上方：文件列表区
        file_box = ttk.LabelFrame(self.tab_excel, text="1. 选择 Excel / CSV 文件（支持拖入）", padding=8)
        file_box.pack(fill="both", expand=True)

        btn_row = ttk.Frame(file_box)
        btn_row.pack(fill="x", pady=(0, 6))
        ttk.Button(btn_row, text="添加文件", command=self._excel_add_files).pack(side="left", padx=(0, 6))
        ttk.Button(btn_row, text="添加文件夹", command=self._excel_add_folder).pack(side="left", padx=(0, 6))
        ttk.Button(btn_row, text="移除选中", command=self._excel_remove_selected).pack(side="left", padx=(0, 6))
        ttk.Button(btn_row, text="清空列表", command=self._excel_clear).pack(side="left")
        self.excel_count_var = tk.StringVar(value="已选 0 个文件")
        ttk.Label(btn_row, textvariable=self.excel_count_var, style="Hint.TLabel").pack(side="right")

        tree_frame = ttk.Frame(file_box)
        tree_frame.pack(fill="both", expand=True)
        self.excel_tree = ttk.Treeview(tree_frame, columns=("name", "path"), show="headings", height=6)
        self.excel_tree.heading("name", text="文件名")
        self.excel_tree.heading("path", text="所在路径")
        self.excel_tree.column("name", width=240, anchor="w")
        self.excel_tree.column("path", width=560, anchor="w")
        vsb = ttk.Scrollbar(tree_frame, orient="vertical", command=self.excel_tree.yview)
        self.excel_tree.configure(yscrollcommand=vsb.set)
        self.excel_tree.pack(side="left", fill="both", expand=True)
        vsb.pack(side="right", fill="y")
        self.excel_tree.bind("<<TreeviewSelect>>", lambda _e: self._excel_sync_active_split_file())

        # 中部：参数区
        param_box = ttk.LabelFrame(self.tab_excel, text="2. 设置参数", padding=8)
        param_box.pack(fill="x", pady=(8, 0))

        self.excel_split_params = ttk.Frame(param_box)
        self.excel_split_info_var = tk.StringVar(value="当前待拆分：未选择（请先添加一个表格文件）")
        ttk.Label(self.excel_split_params, textvariable=self.excel_split_info_var).pack(anchor="w", pady=(0, 4))
        r1 = ttk.Frame(self.excel_split_params)
        r1.pack(fill="x", pady=2)
        ttk.Label(r1, text="工作表：").pack(side="left")
        self.excel_sheet_var = tk.StringVar()
        self.excel_sheet_cb = ttk.Combobox(r1, textvariable=self.excel_sheet_var, width=18, state="readonly")
        self.excel_sheet_cb.pack(side="left", padx=(4, 14))
        self.excel_sheet_cb.bind("<<ComboboxSelected>>", lambda _e: self._excel_reload_columns())

        ttk.Label(r1, text="表头行：").pack(side="left")
        self.excel_header_row_var = tk.IntVar(value=1)
        header_spin = ttk.Spinbox(
            r1,
            from_=1,
            to=50,
            width=5,
            textvariable=self.excel_header_row_var,
            command=self._excel_reload_columns,
        )
        header_spin.pack(side="left", padx=(4, 14))
        header_spin.bind("<FocusOut>", lambda _e: self._excel_reload_columns())
        header_spin.bind("<Return>", lambda _e: self._excel_reload_columns())

        ttk.Label(r1, text="拆分列：").pack(side="left")
        self.excel_key_col_var = tk.StringVar()
        self.excel_key_col_cb = ttk.Combobox(r1, textvariable=self.excel_key_col_var, width=20, state="readonly")
        self.excel_key_col_cb.pack(side="left", padx=(4, 8))

        ttk.Button(r1, text="读取列名", command=self._excel_reload_columns).pack(side="left")

        r2 = ttk.Frame(self.excel_split_params)
        r2.pack(fill="x", pady=(6, 0))
        self.excel_payslip_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(
            r2,
            text="工资条模式（每个文件在每条数据行上方插入表头标题行，方便逐人打印）",
            variable=self.excel_payslip_var,
        ).pack(side="left")

        self.excel_merge_params = ttk.Frame(param_box)
        self.excel_add_source_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(
            self.excel_merge_params,
            text="在末列添加「来源文件」列（写入原文件名，方便核对回溯）",
            variable=self.excel_add_source_var,
        ).pack(anchor="w")
        ttk.Label(
            self.excel_merge_params,
            text="合并规则：以首个有效文件的首行表头为准，列名集合一致时自动对齐列顺序，缺/多列文件跳过并在 log.txt 记录差异列。",
            style="Hint.TLabel",
        ).pack(anchor="w", pady=(4, 0))

        self.excel_out_dir_var = tk.StringVar(value="")
        self.excel_out_row, *_ = self._build_out_dir_row(param_box, self.excel_out_dir_var)

        ttk.Label(
            param_box,
            text="提示：公式单元格仅保留计算缓存值；拆分不保留合并单元格/条件格式/图表；不支持 .xlsm。",
            style="Hint.TLabel",
        ).pack(anchor="w", pady=(6, 0))

        self._on_excel_mode_change()

        # 下方：执行栏
        self.excel_bar = self._build_action_bar(self.tab_excel, "开始处理", self._start_excel_task)

    def _reset_bar(self, bar: Optional[dict[str, Any]], msg: str = "就绪：请选择文件 → 确认参数 → 点击开始") -> None:
        if bar is None or self._is_running:
            return
        bar["pbar"].configure(value=0)
        bar["status_var"].set(msg)

    def _on_excel_mode_change(self) -> None:
        if hasattr(self, "excel_bar"):
            self._reset_bar(self.excel_bar)
        if self.excel_mode_var.get() == "split":
            self.excel_merge_params.pack_forget()
            self.excel_split_params.pack(fill="x", before=self.excel_out_row)
            self._excel_reload_sheets()
        else:
            self.excel_split_params.pack_forget()
            self.excel_merge_params.pack(fill="x", before=self.excel_out_row)

    def _excel_refresh_tree(self) -> None:
        self.excel_tree.delete(*self.excel_tree.get_children())
        for p in self.excel_files:
            path_obj = Path(p)
            self.excel_tree.insert("", "end", values=(path_obj.name, str(path_obj.parent)))
        self.excel_count_var.set(f"已选 {len(self.excel_files)} 个文件")
        active_split = self._excel_active_split_file()
        if active_split:
            self.excel_split_info_var.set(f"当前待拆分：{Path(active_split).name}")
        else:
            self.excel_split_info_var.set("当前待拆分：未选择（请先添加一个表格文件）")
        if self.excel_mode_var.get() == "split":
            self._excel_reload_sheets()

    def _excel_add_paths(self, paths: list[str]) -> None:
        exts = SUPPORTED_SPLIT_EXTS if self.excel_mode_var.get() == "split" else SUPPORTED_MERGE_EXTS
        xlsm_files = _collect_files_from_paths(paths, allowed_exts={".xlsm"})
        files, skipped = _collect_files_with_skipped(paths, allowed_exts=exts)
        if xlsm_files:
            sample = "、".join(Path(p).name for p in xlsm_files[:3])
            suffix = f" 等 {len(xlsm_files)} 个文件" if len(xlsm_files) > 3 else ""
            messagebox.showwarning(
                "不支持 .xlsm 宏文件",
                f"检测到带宏的 .xlsm 文件（{sample}{suffix}）。\n"
                "本工具不支持 .xlsm 格式，请先在 Excel 中另存为 .xlsx 后再添加。",
            )
            skipped = max(0, skipped - len(xlsm_files))
        if not files:
            if not xlsm_files:
                messagebox.showinfo("提示", "未找到可处理的 .xlsx / .xls / .csv 文件。")
            return
        if hasattr(self, "excel_bar"):
            self._reset_bar(self.excel_bar)
        if self.excel_mode_var.get() == "split":
            # 按列拆分聚焦单个源文件：已有不同文件时先确认再替换，多文件时明确告知
            new_src = files[0]
            if self.excel_files and self.excel_files[0].lower() != new_src.lower():
                if not messagebox.askyesno(
                    "替换当前待拆分文件",
                    f"当前待拆分文件为：{Path(self.excel_files[0]).name}\n"
                    f"是否替换为新文件：{Path(new_src).name}？",
                ):
                    return
            self.excel_files = [new_src]
            if len(files) > 1:
                messagebox.showinfo(
                    "单文件拆分提示",
                    f"按列拆分一次仅处理单个表格文件，已选用：{Path(new_src).name}\n"
                    f"（其余 {len(files) - 1} 个文件已忽略；如需批量汇总请切换为「多表合并」模式）。",
                )
        else:
            existing = {p.lower() for p in self.excel_files}
            for f in files:
                if f.lower() not in existing:
                    self.excel_files.append(f)
                    existing.add(f.lower())
        self._excel_refresh_tree()
        if skipped > 0 and hasattr(self, "excel_bar") and not self._is_running:
            self.excel_bar["status_var"].set(f"已添加文件（自动跳过 {skipped} 个非表格文件）")

    def _excel_add_files(self) -> None:
        filetypes = [("表格文件", "*.xlsx *.xls *.csv"), ("所有文件", "*.*")]
        if self.excel_mode_var.get() == "split":
            chosen = filedialog.askopenfilename(title="选择要拆分的表格文件", filetypes=filetypes)
            if chosen:
                self._excel_add_paths([chosen])
        else:
            chosen_list = filedialog.askopenfilenames(title="选择要合并的多个表格文件", filetypes=filetypes)
            if chosen_list:
                self._excel_add_paths(list(chosen_list))

    def _excel_add_folder(self) -> None:
        folder = filedialog.askdirectory(title="选择包含表格文件的文件夹")
        if folder:
            self._excel_add_paths([folder])

    def _excel_remove_selected(self) -> None:
        sel = self.excel_tree.selection()
        if not sel:
            return
        indices = sorted((self.excel_tree.index(item) for item in sel), reverse=True)
        for idx in indices:
            if 0 <= idx < len(self.excel_files):
                self.excel_files.pop(idx)
        self._excel_refresh_tree()
        if not self.excel_files and hasattr(self, "excel_bar"):
            self._reset_bar(self.excel_bar)

    def _excel_clear(self) -> None:
        self.excel_files.clear()
        self.excel_sheet_cb["values"] = []
        self.excel_sheet_var.set("")
        self.excel_key_col_cb["values"] = []
        self.excel_key_col_var.set("")
        self._excel_refresh_tree()
        if hasattr(self, "excel_bar"):
            self._reset_bar(self.excel_bar)

    def _excel_active_split_file(self) -> Optional[str]:
        if not self.excel_files:
            return None
        sel = self.excel_tree.selection()
        if sel:
            idx = self.excel_tree.index(sel[0])
            if 0 <= idx < len(self.excel_files):
                return self.excel_files[idx]
        return self.excel_files[0]

    def _excel_sync_active_split_file(self) -> None:
        if self.excel_mode_var.get() == "split":
            self._excel_reload_sheets()

    def _excel_reload_sheets(self) -> None:
        src = self._excel_active_split_file()
        self._excel_meta_seq += 1
        seq = self._excel_meta_seq
        if not src:
            self.excel_sheet_cb["values"] = []
            self.excel_sheet_var.set("")
            self.excel_key_col_cb["values"] = []
            self.excel_key_col_var.set("")
            return

        preferred_sheet = self.excel_sheet_var.get().strip() or None
        try:
            header_row = int(self.excel_header_row_var.get())
            if header_row < 1:
                header_row = 1
        except (TypeError, ValueError, tk.TclError):
            header_row = 1

        if hasattr(self, "excel_bar") and not self._is_running:
            self.excel_bar["status_var"].set(f"正在后台读取工作表与列名：{Path(src).name}...")

        def _load_meta() -> None:
            try:
                sheets = get_excel_sheets(src)
                chosen = preferred_sheet if (preferred_sheet in sheets) else (sheets[0] if sheets else None)
                cols = get_excel_columns(src, sheet=chosen, header_row=header_row) if chosen else []
                self._msg_queue.put(("excel_meta", (seq, src, sheets, chosen or "", cols, None)))
            except Exception as exc:
                self._msg_queue.put(("excel_meta", (seq, src, [], "", [], str(exc))))

        threading.Thread(target=_load_meta, daemon=True).start()

    def _excel_reload_columns(self) -> None:
        src = self._excel_active_split_file()
        if not src:
            return
        try:
            header_row = int(self.excel_header_row_var.get())
            if header_row < 1:
                raise ValueError
        except (TypeError, ValueError, tk.TclError):
            messagebox.showwarning("提示", "表头行号请填写大于等于 1 的整数。")
            return

        self._excel_meta_seq += 1
        seq = self._excel_meta_seq
        sheet = self.excel_sheet_var.get().strip() or None
        if hasattr(self, "excel_bar") and not self._is_running:
            self.excel_bar["status_var"].set(f"正在后台读取第 {header_row} 行列名...")

        def _load_cols() -> None:
            try:
                cols = get_excel_columns(src, sheet=sheet, header_row=header_row)
                self._msg_queue.put(("excel_cols", (seq, src, cols, None)))
            except Exception as exc:
                self._msg_queue.put(("excel_cols", (seq, src, [], str(exc))))

        threading.Thread(target=_load_cols, daemon=True).start()

    def _start_excel_task(self) -> None:
        mode = self.excel_mode_var.get()
        out_dir = self.excel_out_dir_var.get().strip() or None

        if mode == "split":
            src = self._excel_active_split_file()
            if not src:
                messagebox.showwarning("提示", "请先添加一个要拆分的 Excel 或 CSV 文件。")
                return
            key_col = self.excel_key_col_var.get().strip()
            if not key_col:
                messagebox.showwarning("提示", "请先选择要按哪一列进行拆分。")
                return
            try:
                header_row = int(self.excel_header_row_var.get())
                if header_row < 1:
                    raise ValueError
            except Exception:
                messagebox.showwarning("提示", "表头行号必须是大于等于 1 的整数。")
                return
            sheet = self.excel_sheet_var.get().strip() or None
            payslip_mode = bool(self.excel_payslip_var.get())

            def _job(progress_cb: Callable[[int, int, str], None], cancel_event: threading.Event) -> dict[str, Any]:
                return split_excel(
                    src,
                    sheet,
                    key_col,
                    out_dir,
                    progress_cb,
                    header_row=header_row,
                    payslip_mode=payslip_mode,
                    cancel_event=cancel_event,
                )

            self._run_background_task("excel_split", self.excel_bar, _job)
        else:
            if len(self.excel_files) < 2:
                messagebox.showwarning("提示", "多表合并至少需要选择 2 个文件。")
                return
            files_snapshot = list(self.excel_files)
            add_source = bool(self.excel_add_source_var.get())

            def _job(progress_cb: Callable[[int, int, str], None], cancel_event: threading.Event) -> dict[str, Any]:
                return merge_excels(
                    files_snapshot,
                    out_dir,
                    add_source,
                    progress_cb,
                    cancel_event=cancel_event,
                )

            self._run_background_task("excel_merge", self.excel_bar, _job)

    # ------------------------------------------------------------------
    # 页签 2：PDF 工具 (F-03, F-04)
    # ------------------------------------------------------------------
    def _build_pdf_tab(self) -> None:
        mode_bar = ttk.Frame(self.tab_pdf)
        mode_bar.pack(fill="x", pady=(0, 6))

        self.pdf_mode_var = tk.StringVar(value="merge")
        ttk.Label(mode_bar, text="功能模式：").pack(side="left")
        ttk.Radiobutton(
            mode_bar,
            text="PDF 合并（按顺序合成一个文件）",
            variable=self.pdf_mode_var,
            value="merge",
            command=self._on_pdf_mode_change,
        ).pack(side="left", padx=(4, 16))
        ttk.Radiobutton(
            mode_bar,
            text="PDF 拆分（按页码范围 / 按每 N 页）",
            variable=self.pdf_mode_var,
            value="split",
            command=self._on_pdf_mode_change,
        ).pack(side="left")

        # 上方：文件列表区
        file_box = ttk.LabelFrame(self.tab_pdf, text="1. 选择 PDF 文件（支持拖入，合并按列表顺序执行）", padding=8)
        file_box.pack(fill="both", expand=True)

        btn_row = ttk.Frame(file_box)
        btn_row.pack(fill="x", pady=(0, 6))
        ttk.Button(btn_row, text="添加 PDF", command=self._pdf_add_files).pack(side="left", padx=(0, 6))
        ttk.Button(btn_row, text="添加文件夹", command=self._pdf_add_folder).pack(side="left", padx=(0, 6))
        self.pdf_up_btn = ttk.Button(btn_row, text="上移", command=self._pdf_move_up)
        self.pdf_up_btn.pack(side="left", padx=(0, 4))
        self.pdf_down_btn = ttk.Button(btn_row, text="下移", command=self._pdf_move_down)
        self.pdf_down_btn.pack(side="left", padx=(0, 6))
        ttk.Button(btn_row, text="移除选中", command=self._pdf_remove_selected).pack(side="left", padx=(0, 6))
        ttk.Button(btn_row, text="清空列表", command=self._pdf_clear).pack(side="left")

        self.pdf_count_var = tk.StringVar(value="已选 0 个 PDF")
        ttk.Label(btn_row, textvariable=self.pdf_count_var, style="Hint.TLabel").pack(side="right")

        tree_frame = ttk.Frame(file_box)
        tree_frame.pack(fill="both", expand=True)
        self.pdf_tree = ttk.Treeview(tree_frame, columns=("name", "pages", "path"), show="headings", height=6)
        self.pdf_tree.heading("name", text="文件名")
        self.pdf_tree.heading("pages", text="页数 / 状态")
        self.pdf_tree.heading("path", text="所在路径")
        self.pdf_tree.column("name", width=240, anchor="w")
        self.pdf_tree.column("pages", width=130, anchor="center")
        self.pdf_tree.column("path", width=430, anchor="w")
        vsb = ttk.Scrollbar(tree_frame, orient="vertical", command=self.pdf_tree.yview)
        self.pdf_tree.configure(yscrollcommand=vsb.set)
        self.pdf_tree.pack(side="left", fill="both", expand=True)
        vsb.pack(side="right", fill="y")
        self.pdf_tree.bind("<<TreeviewSelect>>", lambda _e: self._pdf_update_split_info())

        # 中部：参数区
        param_box = ttk.LabelFrame(self.tab_pdf, text="2. 设置参数", padding=8)
        param_box.pack(fill="x", pady=(8, 0))

        self.pdf_merge_params = ttk.Frame(param_box)
        self.pdf_merge_summary_var = tk.StringVar(value="提示：请添加至少 2 个 PDF 文件，可使用「上移」「下移」调整合并顺序。")
        ttk.Label(self.pdf_merge_params, textvariable=self.pdf_merge_summary_var).pack(anchor="w")
        ttk.Label(
            self.pdf_merge_params,
            text="加密或损坏的 PDF 将自动跳过并记入日志；保留原稿页面与基础元数据，按源文件生成顶层导航书签（不保留原嵌套书签，复杂表单可能不完整）。",
            style="Hint.TLabel",
        ).pack(anchor="w", pady=(4, 0))

        self.pdf_split_params = ttk.Frame(param_box)
        self.pdf_split_info_var = tk.StringVar(value="待拆分文件：未选择")
        ttk.Label(self.pdf_split_params, textvariable=self.pdf_split_info_var).pack(anchor="w", pady=(0, 4))

        self.pdf_split_rule_var = tk.StringVar(value="range")
        sr1 = ttk.Frame(self.pdf_split_params)
        sr1.pack(fill="x", pady=2)
        ttk.Radiobutton(
            sr1,
            text="按页码范围拆分：",
            variable=self.pdf_split_rule_var,
            value="range",
        ).pack(side="left")
        self.pdf_range_var = tk.StringVar(value="1-3,5")
        ttk.Entry(sr1, textvariable=self.pdf_range_var, width=26).pack(side="left", padx=(4, 8))
        ttk.Label(sr1, text="例如 1-3,5,8-10，每段输出一个文件", style="Hint.TLabel").pack(side="left")

        sr2 = ttk.Frame(self.pdf_split_params)
        sr2.pack(fill="x", pady=2)
        ttk.Radiobutton(
            sr2,
            text="按每 N 页拆分：",
            variable=self.pdf_split_rule_var,
            value="every_n",
        ).pack(side="left")
        self.pdf_every_n_var = tk.IntVar(value=2)
        ttk.Spinbox(sr2, from_=1, to=500, width=8, textvariable=self.pdf_every_n_var).pack(side="left", padx=(4, 8))
        ttk.Label(sr2, text="页 / 份（末尾不足 N 页照常输出）", style="Hint.TLabel").pack(side="left")

        self.pdf_out_dir_var = tk.StringVar(value="")
        self.pdf_out_row, *_ = self._build_out_dir_row(param_box, self.pdf_out_dir_var)

        self._on_pdf_mode_change()

        # 下方：执行栏
        self.pdf_bar = self._build_action_bar(self.tab_pdf, "开始处理", self._start_pdf_task)

    def _on_pdf_mode_change(self) -> None:
        if self.pdf_mode_var.get() == "merge":
            self.pdf_split_params.pack_forget()
            self.pdf_merge_params.pack(fill="x", before=self.pdf_out_row)
            self.pdf_up_btn.configure(state="normal")
            self.pdf_down_btn.configure(state="normal")
        else:
            self.pdf_merge_params.pack_forget()
            self.pdf_split_params.pack(fill="x", before=self.pdf_out_row)
            self.pdf_up_btn.configure(state="disabled")
            self.pdf_down_btn.configure(state="disabled")
            self._pdf_update_split_info()

    def _pdf_refresh_tree(self, select_idx: Optional[int] = None) -> None:
        if select_idx is None:
            sel = self.pdf_tree.selection()
            if sel:
                select_idx = self.pdf_tree.index(sel[0])

        self.pdf_tree.delete(*self.pdf_tree.get_children())
        valid_pages = 0
        pending_paths: list[str] = []
        for p in self.pdf_files:
            if p not in self.pdf_page_cache:
                page_txt = "读取中..."
                pending_paths.append(p)
            else:
                pages, err = self.pdf_page_cache[p]
                if pages is not None:
                    page_txt = f"{pages} 页"
                    valid_pages += pages
                else:
                    page_txt = err or "无法读取"
            path_obj = Path(p)
            self.pdf_tree.insert("", "end", values=(path_obj.name, page_txt, str(path_obj.parent)))

        if pending_paths:
            self.pdf_count_var.set(
                f"已选 {len(self.pdf_files)} 个 PDF（正在后台读取 {len(pending_paths)} 个文件页数...）"
            )
            self.pdf_merge_summary_var.set(
                f"当前列表共 {len(self.pdf_files)} 个 PDF，正在后台统计总页数（已识别 {valid_pages} 页）..."
            )
            self._pdf_inspect_async(pending_paths)
        else:
            self.pdf_count_var.set(f"已选 {len(self.pdf_files)} 个 PDF（可识别共 {valid_pages} 页）")
            self.pdf_merge_summary_var.set(
                f"当前列表共 {len(self.pdf_files)} 个 PDF，预计可合并总页数：{valid_pages} 页。"
            )

        if select_idx is not None and 0 <= select_idx < len(self.pdf_files):
            children = self.pdf_tree.get_children()
            if select_idx < len(children):
                self.pdf_tree.selection_set(children[select_idx])
                self.pdf_tree.see(children[select_idx])
        self._pdf_update_split_info()

    def _pdf_inspect_async(self, paths: list[str]) -> None:
        self._pdf_inspect_seq += 1
        seq = self._pdf_inspect_seq
        snapshot = list(paths)

        def _worker() -> None:
            results: dict[str, tuple[Optional[int], Optional[str]]] = {}
            for p in snapshot:
                results[p] = inspect_pdf(p)
            self._msg_queue.put(("pdf_inspected", (seq, results)))

        threading.Thread(target=_worker, daemon=True).start()

    def _pdf_active_split_file(self) -> Optional[str]:
        if not self.pdf_files:
            return None
        sel = self.pdf_tree.selection()
        if sel:
            idx = self.pdf_tree.index(sel[0])
            if 0 <= idx < len(self.pdf_files):
                return self.pdf_files[idx]
        return self.pdf_files[0]

    def _pdf_update_split_info(self) -> None:
        src = self._pdf_active_split_file()
        if not src:
            self.pdf_split_info_var.set("待拆分文件：未选择（请先添加一个 PDF 文件）")
            return
        if src not in self.pdf_page_cache:
            self.pdf_split_info_var.set(f"当前待拆分：{Path(src).name}（正在后台读取页数...）")
            return
        pages, err = self.pdf_page_cache.get(src, (None, None))
        name = Path(src).name
        if pages is not None:
            self.pdf_split_info_var.set(f"当前待拆分：{name}（共 {pages} 页，可用页码范围 1 ~ {pages}）")
        else:
            self.pdf_split_info_var.set(f"当前待拆分：{name}（{err or '无法读取'}）")

    def _pdf_add_paths(self, paths: list[str]) -> None:
        files, skipped = _collect_files_with_skipped(paths, allowed_exts={".pdf"})
        if not files:
            messagebox.showinfo("提示", "未找到 .pdf 文件。")
            return
        if self.pdf_mode_var.get() == "split":
            new_pdf = files[0]
            if self.pdf_files and self.pdf_files[0].lower() != new_pdf.lower():
                if not messagebox.askyesno(
                    "替换当前待拆分 PDF",
                    f"当前待拆分文件为：{Path(self.pdf_files[0]).name}\n"
                    f"是否替换为新文件：{Path(new_pdf).name}？",
                ):
                    return
            self.pdf_files = [new_pdf]
            if len(files) > 1:
                messagebox.showinfo(
                    "单文件拆分提示",
                    f"PDF 拆分一次仅处理单个文件，已选用：{Path(new_pdf).name}\n"
                    f"（其余 {len(files) - 1} 个文件已忽略；如需批量合并请切换为「PDF 合并」模式）。",
                )
        else:
            existing = {p.lower() for p in self.pdf_files}
            for f in files:
                if f.lower() not in existing:
                    self.pdf_files.append(f)
                    existing.add(f.lower())
        if hasattr(self, "pdf_bar"):
            self._reset_bar(self.pdf_bar)
        self._pdf_refresh_tree()
        if skipped > 0 and hasattr(self, "pdf_bar") and not self._is_running:
            self.pdf_bar["status_var"].set(f"已添加 PDF（自动跳过 {skipped} 个非 PDF 文件）")

    def _pdf_add_files(self) -> None:
        filetypes = [("PDF 文件", "*.pdf"), ("所有文件", "*.*")]
        if self.pdf_mode_var.get() == "split":
            chosen = filedialog.askopenfilename(title="选择要拆分的 PDF 文件", filetypes=filetypes)
            if chosen:
                self._pdf_add_paths([chosen])
        else:
            chosen_list = filedialog.askopenfilenames(title="选择要合并的多个 PDF 文件", filetypes=filetypes)
            if chosen_list:
                self._pdf_add_paths(list(chosen_list))

    def _pdf_add_folder(self) -> None:
        folder = filedialog.askdirectory(title="选择包含 PDF 文件的文件夹")
        if folder:
            self._pdf_add_paths([folder])

    def _pdf_move_up(self) -> None:
        sel = self.pdf_tree.selection()
        if not sel:
            return
        idx = self.pdf_tree.index(sel[0])
        if idx > 0:
            self.pdf_files[idx - 1], self.pdf_files[idx] = self.pdf_files[idx], self.pdf_files[idx - 1]
            self._pdf_refresh_tree(select_idx=idx - 1)

    def _pdf_move_down(self) -> None:
        sel = self.pdf_tree.selection()
        if not sel:
            return
        idx = self.pdf_tree.index(sel[0])
        if idx < len(self.pdf_files) - 1:
            self.pdf_files[idx + 1], self.pdf_files[idx] = self.pdf_files[idx], self.pdf_files[idx + 1]
            self._pdf_refresh_tree(select_idx=idx + 1)

    def _pdf_remove_selected(self) -> None:
        sel = self.pdf_tree.selection()
        if not sel:
            return
        indices = sorted((self.pdf_tree.index(item) for item in sel), reverse=True)
        for idx in indices:
            if 0 <= idx < len(self.pdf_files):
                removed = self.pdf_files.pop(idx)
                self.pdf_page_cache.pop(removed, None)
        self._pdf_refresh_tree()
        if not self.pdf_files and hasattr(self, "pdf_bar"):
            self._reset_bar(self.pdf_bar)

    def _pdf_clear(self) -> None:
        self.pdf_files.clear()
        self.pdf_page_cache.clear()
        self._pdf_refresh_tree()
        if hasattr(self, "pdf_bar"):
            self._reset_bar(self.pdf_bar)

    def _start_pdf_task(self) -> None:
        mode = self.pdf_mode_var.get()
        out_dir = self.pdf_out_dir_var.get().strip() or None

        if mode == "merge":
            if len(self.pdf_files) < 2:
                messagebox.showwarning("提示", "PDF 合并至少需要选择 2 个文件。")
                return
            files_snapshot = list(self.pdf_files)

            def _job(progress_cb: Callable[[int, int, str], None], cancel_event: threading.Event) -> dict[str, Any]:
                return merge_pdfs(files_snapshot, out_dir, progress_cb, cancel_event=cancel_event)

            self._run_background_task("pdf_merge", self.pdf_bar, _job)
        else:
            src = self._pdf_active_split_file()
            if not src:
                messagebox.showwarning("提示", "请先添加一个要拆分的 PDF 文件。")
                return
            split_mode = self.pdf_split_rule_var.get()
            if split_mode == "range":
                spec: Any = self.pdf_range_var.get().strip()
                if not spec:
                    messagebox.showwarning("提示", "请填写页码范围，例如：1-3,5,8-10。")
                    return
            else:
                try:
                    spec = int(self.pdf_every_n_var.get())
                    if spec < 1:
                        raise ValueError
                except Exception:
                    messagebox.showwarning("提示", "每份页数必须是大于等于 1 的整数。")
                    return

            def _job(progress_cb: Callable[[int, int, str], None], cancel_event: threading.Event) -> dict[str, Any]:
                return split_pdf(src, split_mode, spec, out_dir, progress_cb, cancel_event=cancel_event)

            self._run_background_task("pdf_split", self.pdf_bar, _job)

    # ------------------------------------------------------------------
    # 页签 3：文件与图片 (F-05, F-06)
    # ------------------------------------------------------------------
    def _build_file_tab(self) -> None:
        mode_bar = ttk.Frame(self.tab_file)
        mode_bar.pack(fill="x", pady=(0, 6))

        self.file_mode_var = tk.StringVar(value="rename")
        ttk.Label(mode_bar, text="功能模式：").pack(side="left")
        ttk.Radiobutton(
            mode_bar,
            text="批量重命名（预览无冲突后执行）",
            variable=self.file_mode_var,
            value="rename",
            command=self._on_file_mode_change,
        ).pack(side="left", padx=(4, 16))
        ttk.Radiobutton(
            mode_bar,
            text="图片批量压缩与改尺寸",
            variable=self.file_mode_var,
            value="image",
            command=self._on_file_mode_change,
        ).pack(side="left")

        self.rename_container = ttk.Frame(self.tab_file)
        self.image_container = ttk.Frame(self.tab_file)

        self._build_rename_panel(self.rename_container)
        self._build_image_panel(self.image_container)
        self._on_file_mode_change()

    def _on_file_mode_change(self) -> None:
        if self.file_mode_var.get() == "rename":
            self.image_container.pack_forget()
            self.rename_container.pack(fill="both", expand=True)
        else:
            self.rename_container.pack_forget()
            self.image_container.pack(fill="both", expand=True)

    # ---- 子面板 3A：批量重命名 (F-05) ----
    def _build_rename_panel(self, parent: ttk.Frame) -> None:
        file_box = ttk.LabelFrame(parent, text="1. 选择文件与重命名预览（支持拖入，红字表示存在冲突）", padding=8)
        file_box.pack(fill="both", expand=True)

        btn_row = ttk.Frame(file_box)
        btn_row.pack(fill="x", pady=(0, 6))
        ttk.Button(btn_row, text="添加文件", command=self._rename_add_files).pack(side="left", padx=(0, 6))
        ttk.Button(btn_row, text="添加文件夹", command=self._rename_add_folder).pack(side="left", padx=(0, 6))
        ttk.Button(btn_row, text="移除选中", command=self._rename_remove_selected).pack(side="left", padx=(0, 6))
        ttk.Button(btn_row, text="清空列表", command=self._rename_clear).pack(side="left", padx=(0, 6))
        ttk.Button(btn_row, text="从撤销清单恢复", command=self._undo_rename_from_file).pack(side="left")
        self.rename_count_var = tk.StringVar(value="已选 0 个文件（请点击「预览」后再执行）")
        ttk.Label(btn_row, textvariable=self.rename_count_var, style="Hint.TLabel").pack(side="right")

        tree_frame = ttk.Frame(file_box)
        tree_frame.pack(fill="both", expand=True)
        self.rename_tree = ttk.Treeview(tree_frame, columns=("orig", "new", "status"), show="headings", height=5)
        self.rename_tree.heading("orig", text="原文件名")
        self.rename_tree.heading("new", text="新文件名（预览）")
        self.rename_tree.heading("status", text="检查结果")
        self.rename_tree.column("orig", width=270, anchor="w")
        self.rename_tree.column("new", width=290, anchor="w")
        self.rename_tree.column("status", width=220, anchor="w")
        self.rename_tree.tag_configure("conflict", foreground="#DC2626", background="#FEE2E2")
        self.rename_tree.tag_configure("warn", foreground="#B45309", background="#FEF3C7")
        self.rename_tree.tag_configure("ok", foreground="#0F766E")

        vsb = ttk.Scrollbar(tree_frame, orient="vertical", command=self.rename_tree.yview)
        self.rename_tree.configure(yscrollcommand=vsb.set)
        self.rename_tree.pack(side="left", fill="both", expand=True)
        vsb.pack(side="right", fill="y")

        param_box = ttk.LabelFrame(parent, text="2. 组合命名规则（任意修改规则后需重新点预览）", padding=8)
        param_box.pack(fill="x", pady=(6, 0))

        self.rn_prefix_var = tk.StringVar(value="")
        self.rn_suffix_var = tk.StringVar(value="")
        self.rn_find_var = tk.StringVar(value="")
        self.rn_replace_var = tk.StringVar(value="")
        self.rn_use_seq_var = tk.BooleanVar(value=True)
        self.rn_seq_start_var = tk.IntVar(value=1)
        self.rn_seq_digits_var = tk.IntVar(value=3)
        self.rn_seq_pos_var = tk.StringVar(value="名后")
        self.rn_ext_case_var = tk.StringVar(value="保持不变")
        self.rn_in_place_var = tk.BooleanVar(value=False)
        self.rn_out_dir_var = tk.StringVar(value="")

        for var in (
            self.rn_prefix_var,
            self.rn_suffix_var,
            self.rn_find_var,
            self.rn_replace_var,
            self.rn_use_seq_var,
            self.rn_seq_start_var,
            self.rn_seq_digits_var,
            self.rn_seq_pos_var,
            self.rn_ext_case_var,
            self.rn_in_place_var,
            self.rn_out_dir_var,
        ):
            var.trace_add("write", lambda *_args: self._invalidate_rename_preview())

        r1 = ttk.Frame(param_box)
        r1.pack(fill="x", pady=2)
        ttk.Label(r1, text="加前缀：").pack(side="left")
        ttk.Entry(r1, textvariable=self.rn_prefix_var, width=14).pack(side="left", padx=(2, 10))
        ttk.Label(r1, text="加后缀：").pack(side="left")
        ttk.Entry(r1, textvariable=self.rn_suffix_var, width=14).pack(side="left", padx=(2, 10))
        ttk.Label(r1, text="查找：").pack(side="left")
        ttk.Entry(r1, textvariable=self.rn_find_var, width=12).pack(side="left", padx=(2, 6))
        ttk.Label(r1, text="替换为：").pack(side="left")
        ttk.Entry(r1, textvariable=self.rn_replace_var, width=12).pack(side="left", padx=(2, 0))

        r2 = ttk.Frame(param_box)
        r2.pack(fill="x", pady=(4, 2))
        ttk.Checkbutton(r2, text="启用序号", variable=self.rn_use_seq_var).pack(side="left", padx=(0, 8))
        ttk.Label(r2, text="起始：").pack(side="left")
        ttk.Spinbox(r2, from_=0, to=99999, width=5, textvariable=self.rn_seq_start_var).pack(side="left", padx=(2, 8))
        ttk.Label(r2, text="位数：").pack(side="left")
        ttk.Spinbox(r2, from_=1, to=6, width=4, textvariable=self.rn_seq_digits_var).pack(side="left", padx=(2, 8))
        ttk.Label(r2, text="位置：").pack(side="left")
        ttk.Combobox(r2, textvariable=self.rn_seq_pos_var, values=["名后", "名前"], width=6, state="readonly").pack(
            side="left", padx=(2, 12)
        )
        ttk.Label(r2, text="扩展名：").pack(side="left")
        ttk.Combobox(
            r2,
            textvariable=self.rn_ext_case_var,
            values=["保持不变", "转小写", "转大写"],
            width=9,
            state="readonly",
        ).pack(side="left", padx=(2, 0))

        r3 = ttk.Frame(param_box)
        r3.pack(fill="x", pady=(4, 0))
        ttk.Checkbutton(
            r3,
            text="高级选项：原地改名（直接修改源文件，执行前需二次确认；默认复制到新文件夹更安全）",
            variable=self.rn_in_place_var,
            command=self._toggle_rename_out_dir_state,
        ).pack(side="left")

        _, *self.rn_out_widgets = self._build_out_dir_row(param_box, self.rn_out_dir_var)

        self.rename_bar = self._build_action_bar(
            parent,
            start_text="开始执行",
            start_cmd=self._start_rename_task,
            extra_left_btn=("预览重命名", self._preview_rename),
        )
        # 未预览前不得执行
        self.rename_bar["start_btn"].configure(state="disabled")

    def _toggle_rename_out_dir_state(self) -> None:
        state = "disabled" if self.rn_in_place_var.get() else "normal"
        for w in self.rn_out_widgets:
            w.configure(state=state)

    def _invalidate_rename_preview(self) -> None:
        self.rename_preview_valid = False
        self.rename_plan = []
        if hasattr(self, "rename_bar") and not self._is_running:
            self.rename_bar["start_btn"].configure(state="disabled")
            if self.rename_files:
                self.rename_count_var.set(f"已选 {len(self.rename_files)} 个文件（参数已变更，请重新点击「预览重命名」）")
                self._reset_bar(self.rename_bar, msg="参数已变更：请先点击「预览重命名」检查无冲突后再执行")
            else:
                self.rename_count_var.set("已选 0 个文件（请点击「预览」后再执行）")
                self._reset_bar(self.rename_bar)

    def _rename_refresh_tree_raw(self) -> None:
        self._invalidate_rename_preview()
        self.rename_tree.delete(*self.rename_tree.get_children())
        for p in self.rename_files:
            self.rename_tree.insert("", "end", values=(Path(p).name, "（请点预览查看）", "未预览"))
        self.rename_count_var.set(f"已选 {len(self.rename_files)} 个文件（请先点「预览重命名」）")

    def _rename_add_paths(self, paths: list[str]) -> None:
        # 若目录中存在上次异常崩溃残留的恢复日志，先提示一键恢复临时文件
        checked_dirs: set[Path] = set()
        for raw in paths:
            p = Path(raw)
            d = p if p.is_dir() else p.parent
            if d.exists() and d not in checked_dirs:
                checked_dirs.add(d)
                if list(d.glob(".__rename_journal_*.json")):
                    if messagebox.askyesno(
                        "检测到上次改名中断残留",
                        f"在目录「{d}」中检测到上次原地改名异常中断残留的恢复日志。\n\n是否先自动恢复残留的临时文件？",
                    ):
                        rec = recover_crashed_renames(d)
                        messagebox.showinfo(
                            "恢复完成",
                            f"已恢复 {rec['ok']} 个临时文件，失败 {len(rec['failed'])} 个。",
                        )

        files = _collect_files_from_paths(paths, allowed_exts=None)
        if not files:
            messagebox.showinfo("提示", "未找到可添加的文件。")
            return
        existing = {p.lower() for p in self.rename_files}
        for f in files:
            if f.lower() not in existing:
                self.rename_files.append(f)
                existing.add(f.lower())
        self._rename_refresh_tree_raw()

    def _rename_add_files(self) -> None:
        chosen = filedialog.askopenfilenames(title="选择要批量重命名的文件")
        if chosen:
            self._rename_add_paths(list(chosen))

    def _rename_add_folder(self) -> None:
        folder = filedialog.askdirectory(title="选择包含待重命名文件的文件夹")
        if folder:
            self._rename_add_paths([folder])

    def _rename_remove_selected(self) -> None:
        sel = self.rename_tree.selection()
        if not sel:
            return
        indices = sorted((self.rename_tree.index(item) for item in sel), reverse=True)
        for idx in indices:
            if 0 <= idx < len(self.rename_files):
                self.rename_files.pop(idx)
        self._rename_refresh_tree_raw()

    def _rename_clear(self) -> None:
        self.rename_files.clear()
        self._rename_refresh_tree_raw()

    def _collect_rename_rules(self) -> dict[str, Any]:
        ext_map = {"保持不变": "keep", "转小写": "lower", "转大写": "upper"}
        pos_map = {"名前": "prefix", "名后": "suffix"}
        try:
            seq_start = int(self.rn_seq_start_var.get())
            seq_digits = int(self.rn_seq_digits_var.get())
        except Exception as exc:
            raise ValueError("序号起始值与位数必须是整数。") from exc
        if seq_start < 0:
            raise ValueError("序号起始值不能为负数。")
        if seq_digits < 1:
            raise ValueError("序号位数必须大于等于 1。")
        return {
            "prefix": self.rn_prefix_var.get(),
            "suffix": self.rn_suffix_var.get(),
            "find": self.rn_find_var.get(),
            "replace": self.rn_replace_var.get(),
            "use_seq": bool(self.rn_use_seq_var.get()),
            "seq_start": seq_start,
            "seq_digits": seq_digits,
            "seq_pos": pos_map.get(self.rn_seq_pos_var.get(), "suffix"),
            "seq_sep": "_",
            "ext_case": ext_map.get(self.rn_ext_case_var.get(), "keep"),
        }

    def _preview_rename(self) -> None:
        if not self.rename_files:
            messagebox.showwarning("提示", "请先添加需要重命名的文件。")
            return
        try:
            rules = self._collect_rename_rules()
        except ValueError as exc:
            messagebox.showwarning("规则有误", str(exc))
            return

        try:
            plan = plan_rename(self.rename_files, rules)
        except ValueError as exc:
            messagebox.showwarning("规则有误", str(exc))
            return
        in_place = bool(self.rn_in_place_var.get())
        out_dir = None if in_place else (self.rn_out_dir_var.get().strip() or None)
        conflicts = find_rename_conflicts(plan, in_place=in_place, out_dir=out_dir)
        warnings = find_rename_warnings(plan, in_place=in_place, out_dir=out_dir)

        self.rename_tree.delete(*self.rename_tree.get_children())
        for idx, (src_str, new_name) in enumerate(plan):
            orig_name = Path(src_str).name
            if idx in conflicts:
                self.rename_tree.insert("", "end", values=(orig_name, new_name, f"冲突：{conflicts[idx]}"), tags=("conflict",))
            elif idx in warnings:
                self.rename_tree.insert("", "end", values=(orig_name, new_name, f"提示：{warnings[idx]}"), tags=("warn",))
            else:
                self.rename_tree.insert("", "end", values=(orig_name, new_name, "正常"), tags=("ok",))

        self.rename_plan = plan
        if conflicts:
            self.rename_preview_valid = False
            self.rename_bar["start_btn"].configure(state="disabled")
            self.rename_count_var.set(f"预览发现 {len(conflicts)} 处冲突（已标红），请调整规则（如启用序号）后重新预览")
            self.rename_bar["status_var"].set(f"预览未通过：发现 {len(conflicts)} 处冲突，请调整规则后重新预览")
            messagebox.showwarning(
                "存在命名冲突",
                f"预览中发现 {len(conflicts)} 处冲突或非法文件名（已在列表中标红）。\n请修改规则或开启序号后重新预览，消除红色冲突后再执行。",
            )
        else:
            self.rename_preview_valid = True
            if not self._is_running:
                self.rename_bar["start_btn"].configure(state="normal")
            if warnings:
                self.rename_count_var.set(
                    f"预览通过：共 {len(plan)} 个文件（其中 {len(warnings)} 个在输出目录已有同名，将自动追加 _2 防覆盖）"
                )
                self.rename_bar["status_var"].set(
                    f"预览通过：共 {len(plan)} 个文件（{len(warnings)} 个将自动追加 _2），可以点击「开始执行」"
                )
            else:
                self.rename_count_var.set(f"预览通过：共 {len(plan)} 个文件，无冲突，可以点击「开始执行」")
                self.rename_bar["status_var"].set(f"预览通过：共 {len(plan)} 个文件，无冲突，可以点击「开始执行」")

    def _undo_rename_from_file(self) -> None:
        if self._is_running:
            messagebox.showinfo("提示", "当前已有任务正在处理中，请稍候。")
            return
        chosen = filedialog.askopenfilename(
            title="选择原地改名生成的撤销清单 (rename_undo_*.json)",
            filetypes=[("撤销清单 JSON", "rename_undo_*.json"), ("JSON 文件", "*.json")],
        )
        if not chosen:
            return
        confirmed = messagebox.askyesno(
            "确认撤销原地改名",
            f"将按撤销清单恢复原文件名：\n{Path(chosen).name}\n\n确认继续吗？",
            icon="warning",
        )
        if not confirmed:
            return

        self._active_rename_in_place = False

        def _job(progress_cb: Callable[[int, int, str], None], cancel_event: threading.Event) -> dict[str, Any]:
            return undo_rename(chosen, progress_cb=progress_cb, cancel_event=cancel_event)

        self._run_background_task("rename_undo", self.rename_bar, _job)

    def _start_rename_task(self) -> None:
        if not self.rename_preview_valid or not self.rename_plan:
            messagebox.showwarning("提示", "请先点击「预览重命名」，确认无红色冲突后再执行。")
            return

        in_place = bool(self.rn_in_place_var.get())
        if in_place:
            confirmed = messagebox.askyesno(
                "原地改名二次确认",
                f"您已勾选「原地改名」，将直接修改这 {len(self.rename_plan)} 个源文件的文件名（不会保留原名副本）。\n\n确认继续原地改名吗？",
                icon="warning",
            )
            if not confirmed:
                return

        plan_snapshot = list(self.rename_plan)
        out_dir = None if in_place else (self.rn_out_dir_var.get().strip() or None)
        self._active_rename_in_place = in_place

        def _job(progress_cb: Callable[[int, int, str], None], cancel_event: threading.Event) -> dict[str, Any]:
            return apply_rename(
                plan_snapshot,
                out_dir,
                in_place=in_place,
                progress_cb=progress_cb,
                cancel_event=cancel_event,
            )

        self._run_background_task("rename", self.rename_bar, _job)

    # ---- 子面板 3B：图片批量压缩与改尺寸 (F-06) ----
    def _build_image_panel(self, parent: ttk.Frame) -> None:
        file_box = ttk.LabelFrame(parent, text="1. 选择图片文件（支持 JPG/PNG/BMP/WebP，支持拖入）", padding=8)
        file_box.pack(fill="both", expand=True)

        btn_row = ttk.Frame(file_box)
        btn_row.pack(fill="x", pady=(0, 6))
        ttk.Button(btn_row, text="添加图片", command=self._image_add_files).pack(side="left", padx=(0, 6))
        ttk.Button(btn_row, text="添加文件夹", command=self._image_add_folder).pack(side="left", padx=(0, 6))
        ttk.Button(btn_row, text="移除选中", command=self._image_remove_selected).pack(side="left", padx=(0, 6))
        ttk.Button(btn_row, text="清空列表", command=self._image_clear).pack(side="left")
        self.image_count_var = tk.StringVar(value="已选 0 张图片")
        ttk.Label(btn_row, textvariable=self.image_count_var, style="Hint.TLabel").pack(side="right")

        tree_frame = ttk.Frame(file_box)
        tree_frame.pack(fill="both", expand=True)
        self.image_tree = ttk.Treeview(tree_frame, columns=("name", "size", "path"), show="headings", height=5)
        self.image_tree.heading("name", text="文件名")
        self.image_tree.heading("size", text="原大小")
        self.image_tree.heading("path", text="所在路径")
        self.image_tree.column("name", width=240, anchor="w")
        self.image_tree.column("size", width=110, anchor="e")
        self.image_tree.column("path", width=440, anchor="w")
        vsb = ttk.Scrollbar(tree_frame, orient="vertical", command=self.image_tree.yview)
        self.image_tree.configure(yscrollcommand=vsb.set)
        self.image_tree.pack(side="left", fill="both", expand=True)
        vsb.pack(side="right", fill="y")

        param_box = ttk.LabelFrame(parent, text="2. 尺寸与压缩参数（自动校正手机竖拍方向）", padding=8)
        param_box.pack(fill="x", pady=(6, 0))

        self.img_rule_mode_var = tk.StringVar(value="max_edge")
        self.img_size_var = tk.IntVar(value=1600)
        self.img_quality_var = tk.IntVar(value=85)
        self._syncing_quality = False
        self.img_keep_png_var = tk.BooleanVar(value=True)
        self.img_out_dir_var = tk.StringVar(value="")

        r1 = ttk.Frame(param_box)
        r1.pack(fill="x", pady=2)
        ttk.Label(r1, text="尺寸规则：").pack(side="left")
        ttk.Radiobutton(r1, text="最长边不超过", variable=self.img_rule_mode_var, value="max_edge").pack(
            side="left", padx=(4, 6)
        )
        ttk.Radiobutton(r1, text="宽度不超过", variable=self.img_rule_mode_var, value="max_width").pack(
            side="left", padx=(0, 6)
        )
        ttk.Radiobutton(r1, text="不改尺寸仅压缩", variable=self.img_rule_mode_var, value="compress_only").pack(
            side="left", padx=(0, 12)
        )
        ttk.Label(r1, text="像素上限：").pack(side="left")
        ttk.Spinbox(r1, from_=200, to=10000, increment=100, width=7, textvariable=self.img_size_var).pack(
            side="left", padx=(2, 4)
        )
        ttk.Label(r1, text="px", style="Hint.TLabel").pack(side="left")

        r2 = ttk.Frame(param_box)
        r2.pack(fill="x", pady=(4, 2))
        ttk.Label(r2, text="JPG 质量：").pack(side="left")
        self.img_quality_desc_var = tk.StringVar(value="85（画质与体积均衡，推荐发群/日常办公）")
        self.img_quality_scale = ttk.Scale(
            r2,
            from_=60,
            to=95,
            orient="horizontal",
            length=180,
            command=self._on_quality_scale_change,
        )
        self.img_quality_scale.set(85)
        self.img_quality_scale.pack(side="left", padx=(4, 6))
        self.img_quality_spin = ttk.Spinbox(
            r2,
            from_=60,
            to=95,
            increment=1,
            width=4,
            textvariable=self.img_quality_var,
        )
        self.img_quality_spin.pack(side="left", padx=(0, 10))
        self.img_quality_spin.bind("<FocusOut>", lambda _e: self._validate_quality_spin())
        self.img_quality_spin.bind("<Return>", lambda _e: self._validate_quality_spin())
        self.img_quality_var.trace_add("write", lambda *_args: self._on_quality_var_change())
        ttk.Label(r2, textvariable=self.img_quality_desc_var, style="Hint.TLabel").pack(side="left")

        r3 = ttk.Frame(param_box)
        r3.pack(fill="x", pady=(2, 0))
        ttk.Checkbutton(
            r3,
            text="带透明背景的 PNG 保留为 PNG 格式（其余统一输出 JPG）",
            variable=self.img_keep_png_var,
        ).pack(side="left")

        self._build_out_dir_row(param_box, self.img_out_dir_var)

        self.image_bar = self._build_action_bar(parent, "开始压缩", self._start_image_task)

    def _update_quality_desc(self, q: int) -> None:
        if q < 75:
            tip = "体积更小，适合微信发群/快速上传"
        elif q <= 86:
            tip = "画质与体积均衡，推荐发群/日常办公"
        else:
            tip = "高画质，适合打印与长期存档"
        self.img_quality_desc_var.set(f"{q}（{tip}）")

    def _on_quality_scale_change(self, val: str) -> None:
        if self._syncing_quality:
            return
        q = max(60, min(95, int(round(float(val)))))
        self._syncing_quality = True
        try:
            self.img_quality_var.set(q)
            self._update_quality_desc(q)
        finally:
            self._syncing_quality = False

    def _on_quality_var_change(self) -> None:
        if self._syncing_quality:
            return
        try:
            q = int(self.img_quality_var.get())
        except (TypeError, ValueError, tk.TclError):
            return
        if 60 <= q <= 95:
            self._syncing_quality = True
            try:
                self.img_quality_scale.set(q)
                self._update_quality_desc(q)
            finally:
                self._syncing_quality = False

    def _validate_quality_spin(self) -> None:
        raw = self.img_quality_spin.get().strip()
        try:
            q = int(raw)
        except (TypeError, ValueError):
            messagebox.showwarning("提示", "JPG 质量请填写 60 至 95 之间的整数，已自动恢复为默认值 85。")
            q = 85
        else:
            if q < 60 or q > 95:
                clamped = max(60, min(95, q))
                messagebox.showwarning("提示", f"JPG 质量仅支持 60 至 95 之间的整数，已自动调整为 {clamped}。")
                q = clamped
            else:
                return
        self._syncing_quality = True
        try:
            self.img_quality_var.set(q)
            self.img_quality_scale.set(q)
            self._update_quality_desc(q)
        finally:
            self._syncing_quality = False

    def _image_refresh_tree(self) -> None:
        self.image_tree.delete(*self.image_tree.get_children())
        total_bytes = 0
        for p in self.image_files:
            path_obj = Path(p)
            try:
                sz = path_obj.stat().st_size
                total_bytes += sz
                sz_txt = format_bytes(sz)
            except OSError:
                sz_txt = "未知"
            self.image_tree.insert("", "end", values=(path_obj.name, sz_txt, str(path_obj.parent)))
        count_txt = f"已选 {len(self.image_files)}/{MAX_BATCH_IMAGES} 张图片（原总大小 {format_bytes(total_bytes)}）"
        if len(self.image_files) > MAX_BATCH_IMAGES:
            count_txt += "【已超上限，请减少图片后处理】"
        self.image_count_var.set(count_txt)

    def _image_add_paths(self, paths: list[str]) -> None:
        files, skipped = _collect_files_with_skipped(paths, allowed_exts=SUPPORTED_IMAGE_EXTS)
        if not files:
            messagebox.showinfo("提示", "未找到支持的图片文件（JPG / PNG / BMP / WebP）。")
            return
        # 轻量预检图片体积与分辨率头信息，超限图片事前提示用户是否过滤
        oversized: list[tuple[str, str]] = []
        valid_files: list[str] = []
        for f in files:
            issue = inspect_image_limits(f)
            if issue is not None:
                oversized.append((f, issue))
            else:
                valid_files.append(f)
        if oversized:
            preview = "\n".join(f"- {Path(p).name}：{reason}" for p, reason in oversized[:5])
            if len(oversized) > 5:
                preview += f"\n... 共 {len(oversized)} 张"
            keep_oversized = messagebox.askyesno(
                "检测到超限或损坏图片",
                f"以下 {len(oversized)} 张图片超出安全上限或已损坏，执行时将被跳过：\n{preview}\n\n"
                "是否仍将其加入列表？（选「否」将自动剔除）",
            )
            to_add = files if keep_oversized else valid_files
        else:
            to_add = files

        if not to_add:
            return
        existing = {p.lower() for p in self.image_files}
        for f in to_add:
            if f.lower() not in existing:
                self.image_files.append(f)
                existing.add(f.lower())
        if hasattr(self, "image_bar"):
            self._reset_bar(self.image_bar)
        self._image_refresh_tree()
        if skipped > 0 and hasattr(self, "image_bar") and not self._is_running:
            self.image_bar["status_var"].set(f"已添加图片（自动跳过 {skipped} 个不支持格式的文件）")

    def _image_add_files(self) -> None:
        chosen = filedialog.askopenfilenames(
            title="选择要压缩改尺寸的图片",
            filetypes=[("图片文件", "*.jpg *.jpeg *.png *.bmp *.webp"), ("所有文件", "*.*")],
        )
        if chosen:
            self._image_add_paths(list(chosen))

    def _image_add_folder(self) -> None:
        folder = filedialog.askdirectory(title="选择包含图片的文件夹")
        if folder:
            self._image_add_paths([folder])

    def _image_remove_selected(self) -> None:
        sel = self.image_tree.selection()
        if not sel:
            return
        indices = sorted((self.image_tree.index(item) for item in sel), reverse=True)
        for idx in indices:
            if 0 <= idx < len(self.image_files):
                self.image_files.pop(idx)
        self._image_refresh_tree()
        if not self.image_files and hasattr(self, "image_bar"):
            self._reset_bar(self.image_bar)

    def _image_clear(self) -> None:
        self.image_files.clear()
        self._image_refresh_tree()
        if hasattr(self, "image_bar"):
            self._reset_bar(self.image_bar)

    def _start_image_task(self) -> None:
        if not self.image_files:
            messagebox.showwarning("提示", "请先添加至少 1 张图片。")
            return
        if len(self.image_files) > MAX_BATCH_IMAGES:
            messagebox.showwarning(
                "图片数量超限",
                f"当前已选 {len(self.image_files)} 张图片，超过单次处理上限 {MAX_BATCH_IMAGES} 张。\n请移除部分图片或分批处理。",
            )
            return
        rule_mode = self.img_rule_mode_var.get()
        size_px = None
        if rule_mode in ("max_edge", "max_width"):
            try:
                size_px = int(self.img_size_var.get())
                if size_px < 1:
                    raise ValueError
            except Exception:
                messagebox.showwarning("提示", "像素上限请填写正整数（例如 1600）。")
                return

        rule = {
            "mode": rule_mode,
            "size": size_px,
            "keep_png_alpha": bool(self.img_keep_png_var.get()),
        }
        try:
            quality = int(self.img_quality_var.get())
            if not (60 <= quality <= 95):
                raise ValueError
        except Exception:
            messagebox.showwarning("提示", "JPG 质量请填写 60 至 95 之间的整数。")
            return
        out_dir = self.img_out_dir_var.get().strip() or None
        files_snapshot = list(self.image_files)

        def _job(progress_cb: Callable[[int, int, str], None], cancel_event: threading.Event) -> dict[str, Any]:
            return resize_images(
                files_snapshot,
                rule,
                quality,
                out_dir,
                progress_cb,
                keep_png_alpha=bool(self.img_keep_png_var.get()),
                cancel_event=cancel_event,
            )

        self._run_background_task("image_resize", self.image_bar, _job)

    # ------------------------------------------------------------------
    # 拖入路由
    # ------------------------------------------------------------------
    def _handle_dropped_paths(self, paths: list[str]) -> None:
        if self._is_running:
            return
        tab_idx = self.notebook.index(self.notebook.select())
        if tab_idx == 0:
            self._excel_add_paths(paths)
        elif tab_idx == 1:
            self._pdf_add_paths(paths)
        elif tab_idx == 2:
            if self.file_mode_var.get() == "rename":
                self._rename_add_paths(paths)
            else:
                self._image_add_paths(paths)

    # ------------------------------------------------------------------
    # 后台子线程调度、进度更新、取消与中文结果弹窗
    # ------------------------------------------------------------------
    def _all_bars(self) -> list[dict[str, Any]]:
        return [self.excel_bar, self.pdf_bar, self.rename_bar, self.image_bar]

    def _set_running_state(self, running: bool, active_bar: Optional[dict[str, Any]] = None) -> None:
        self._is_running = running
        for bar in self._all_bars():
            if running:
                bar["start_btn"].configure(state="disabled")
                if bar["extra_btn"] is not None:
                    bar["extra_btn"].configure(state="disabled")
                bar["cancel_btn"].configure(state="normal" if bar is active_bar else "disabled")
            else:
                if bar is self.rename_bar:
                    bar["start_btn"].configure(state="normal" if self.rename_preview_valid else "disabled")
                else:
                    bar["start_btn"].configure(state="normal")
                if bar["extra_btn"] is not None:
                    bar["extra_btn"].configure(state="normal")
                bar["cancel_btn"].configure(state="disabled")

    def _run_background_task(
        self,
        task_kind: str,
        bar: dict[str, Any],
        job_fn: Callable[[Callable[[int, int, str], None], threading.Event], dict[str, Any]],
    ) -> None:
        if self._is_running:
            messagebox.showinfo("提示", "当前已有任务正在处理中，请稍候或先点击取消。")
            return

        self._active_task_kind = task_kind
        self._active_bar = bar
        self._cancel_event = threading.Event()
        bar["pbar"].configure(value=0, maximum=100)
        bar["status_var"].set("正在校验并准备处理...")
        self._set_running_state(True, active_bar=bar)

        def _progress_cb(current: int, total: int, filename: str) -> None:
            self._msg_queue.put(("progress", (current, total, filename)))

        def _worker() -> None:
            try:
                result = job_fn(_progress_cb, self._cancel_event)  # type: ignore[arg-type]
                self._msg_queue.put(("done", result))
            except Exception as exc:
                self._msg_queue.put(("error", str(exc) or "处理过程中发生未知错误"))

        self._worker_thread = threading.Thread(target=_worker, daemon=True)
        self._worker_thread.start()

    def _shutdown_window(self) -> None:
        self._is_closing = True
        self._drop_hook.uninstall()
        self.root.destroy()

    def _on_close_window(self) -> None:
        if not self._is_running:
            self._shutdown_window()
            return
        confirmed = messagebox.askyesno(
            "任务正在运行",
            "当前有批量处理任务正在执行，直接退出可能导致正在写入的文件损坏。\n\n是否取消当前任务并在安全收尾后退出？",
            icon="warning",
        )
        if confirmed:
            self._close_after_task = True
            self._request_cancel()

    def _request_cancel(self) -> None:
        if self._cancel_event is not None and self._is_running:
            self._cancel_event.set()
            if hasattr(self, "_active_bar"):
                if (self._active_task_kind == "rename" and self._active_rename_in_place) or (
                    self._active_task_kind == "rename_undo"
                ):
                    msg = "正在取消任务，当前步骤完成后将整体回滚原文件..."
                elif self._active_task_kind in ("excel_merge", "pdf_merge"):
                    msg = "正在取消任务，当前文件读取完成后停止（不会生成残缺合并文件）..."
                else:
                    msg = "正在取消任务，当前文件读写完成后立即停止（已完成的结果会保留）..."
                self._active_bar["status_var"].set(msg)
                self._active_bar["cancel_btn"].configure(state="disabled")

    def _poll_queue(self) -> None:
        if self._is_closing:
            return
        try:
            while True:
                kind, payload = self._msg_queue.get_nowait()
                if kind == "dropped_files":
                    self._handle_dropped_paths(payload)
                elif kind == "excel_meta":
                    seq, src, sheets, chosen, cols, err = payload
                    if seq != self._excel_meta_seq or src != self._excel_active_split_file():
                        continue
                    if err:
                        self.excel_sheet_cb["values"] = []
                        self.excel_sheet_var.set("")
                        self.excel_key_col_cb["values"] = []
                        self.excel_key_col_var.set("")
                        if not self._is_running:
                            self.excel_bar["status_var"].set("读取表格失败")
                        messagebox.showwarning("读取表格失败", err)
                    else:
                        self.excel_sheet_cb["values"] = sheets
                        self.excel_sheet_var.set(chosen)
                        self.excel_key_col_cb["values"] = cols
                        if cols:
                            if self.excel_key_col_var.get() not in cols:
                                self.excel_key_col_var.set(cols[0])
                        else:
                            self.excel_key_col_var.set("")
                        if not self._is_running:
                            self.excel_bar["status_var"].set(
                                f"就绪：已加载 {len(sheets)} 个工作表、{len(cols)} 个列名"
                            )
                elif kind == "excel_cols":
                    seq, src, cols, err = payload
                    if seq != self._excel_meta_seq or src != self._excel_active_split_file():
                        continue
                    if err:
                        self.excel_key_col_cb["values"] = []
                        self.excel_key_col_var.set("")
                        if not self._is_running:
                            self.excel_bar["status_var"].set("读取列名失败")
                        messagebox.showwarning("读取列名失败", err)
                    else:
                        self.excel_key_col_cb["values"] = cols
                        if cols:
                            if self.excel_key_col_var.get() not in cols:
                                self.excel_key_col_var.set(cols[0])
                        else:
                            self.excel_key_col_var.set("")
                        if not self._is_running:
                            self.excel_bar["status_var"].set(f"就绪：已读取 {len(cols)} 个列名")
                elif kind == "pdf_inspected":
                    seq, results = payload
                    self.pdf_page_cache.update(results)
                    if seq == self._pdf_inspect_seq:
                        self._pdf_refresh_tree()
                elif kind == "progress":
                    current, total, filename = payload
                    pct = (current / total * 100.0) if total > 0 else 0.0
                    self._active_bar["pbar"].configure(value=pct)
                    self._active_bar["status_var"].set(f"处理中 ({current}/{total})：{filename}")
                elif kind == "done":
                    self._set_running_state(False)
                    cancelled = bool(payload.get("cancelled"))
                    is_in_place_rename = self._active_task_kind == "rename" and self._active_rename_in_place
                    if cancelled:
                        if is_in_place_rename or self._active_task_kind == "rename_undo":
                            self._active_bar["status_var"].set("已取消：已整体回滚，原文件未变动")
                        elif self._active_task_kind in ("excel_merge", "pdf_merge"):
                            self._active_bar["status_var"].set("已取消：合并任务已中止，未生成残缺文件")
                        else:
                            self._active_bar["status_var"].set("已取消：已完成的结果已保留")
                    else:
                        self._active_bar["pbar"].configure(value=100)
                        self._active_bar["status_var"].set(
                            f"处理完成：成功 {payload.get('ok', 0)}，失败 {len(payload.get('failed', []))}"
                        )
                    # 原地改名正常完成后将界面列表同步更新为新路径，避免重复对旧路径执行
                    if not cancelled and is_in_place_rename:
                        mapping = payload.get("path_mapping") or {}
                        if mapping:
                            self.rename_files = [mapping.get(p, p) for p in self.rename_files]
                        self._rename_refresh_tree_raw()
                    if self._close_after_task:
                        self._shutdown_window()
                        return
                    self._show_result_dialog(payload)
                elif kind == "error":
                    self._set_running_state(False)
                    self._active_bar["status_var"].set("处理失败，请检查输入文件与输出目录权限")
                    if self._close_after_task:
                        self._shutdown_window()
                        return
                    messagebox.showerror("处理失败", f"未能完成处理：\n{payload}")
        except queue.Empty:
            pass
        finally:
            if not self._is_closing:
                self.root.after(60, self._poll_queue)

    def _show_result_dialog(self, result: dict[str, Any]) -> None:
        """处理完成后弹窗：清晰汇报成功数、失败数、输出位置，并提供一键打开输出文件夹。"""
        ok_cnt = int(result.get("ok", 0))
        failed_list: list[tuple[str, str]] = list(result.get("failed", []))
        out_dir = str(result.get("out_dir", ""))
        log_file = str(result.get("log_file", ""))
        cancelled = bool(result.get("cancelled", False))

        dlg = tk.Toplevel(self.root)
        dlg.title("任务已取消" if cancelled else "处理完成")
        dlg.transient(self.root)
        dlg.grab_set()
        dlg.resizable(False, False)
        dlg.configure(bg="#FFFFFF")

        body = ttk.Frame(dlg, padding=18)
        body.pack(fill="both", expand=True)

        if cancelled:
            if (self._active_task_kind == "rename" and self._active_rename_in_place) or (
                self._active_task_kind == "rename_undo"
            ):
                headline = "任务已取消（已整体回滚，原文件未变动）"
            elif self._active_task_kind in ("excel_merge", "pdf_merge"):
                headline = "任务已取消（未生成残缺合并文件）"
            else:
                headline = "任务已取消（已完成的结果已保留）"
        else:
            headline = "处理已完成"
        ttk.Label(body, text=headline, font=("Microsoft YaHei UI", 11, "bold"), foreground="#0F766E").pack(
            anchor="w", pady=(0, 10)
        )

        # 三项核心汇报：成功几个、失败几个、输出在哪
        summary_lines = [
            f"• 成功：{ok_cnt} 项",
            f"• 失败：{len(failed_list)} 项",
            f"• 输出位置：{out_dir or '未生成'}",
        ]

        # 补充关键核对指标（合并总行数/空表提示 / 总页数 / 压缩前后体积 / 重名自动改名数）
        if self._active_task_kind == "excel_merge" and ok_cnt > 0:
            summary_lines.append(f"• 共合并数据：{int(result.get('total_rows', 0)):,} 行")
            empty_list: list[str] = list(result.get("empty_files", []))
            if empty_list:
                preview_empty = "、".join(empty_list[:3])
                more = f" 等 {len(empty_list)} 个" if len(empty_list) > 3 else ""
                summary_lines.append(f"• 其中 {len(empty_list)} 个文件 0 行数据（{preview_empty}{more}）")
        elif self._active_task_kind == "pdf_merge" and result.get("total_pages"):
            summary_lines.append(f"• 合并后总页数：{result['total_pages']} 页")
        elif self._active_task_kind == "image_resize" and ok_cnt > 0:
            orig_b = int(result.get("orig_bytes", 0))
            new_b = int(result.get("new_bytes", 0))
            ratio = ((orig_b - new_b) / orig_b * 100.0) if orig_b > 0 else 0.0
            summary_lines.append(
                f"• 体积变化：{format_bytes(orig_b)} → {format_bytes(new_b)}（节省 {ratio:.1f}%）"
            )
            inc_cnt = int(result.get("increased_count", 0))
            inc_b = int(result.get("increased_bytes", 0))
            if inc_cnt > 0:
                summary_lines.append(f"• 体积增大提示：其中 {inc_cnt} 张体积增大（合计 +{format_bytes(inc_b)}）")
        elif self._active_task_kind == "rename":
            if result.get("conflicts"):
                summary_lines.append(f"• 重名防覆盖：已自动追加序号 {len(result['conflicts'])} 个（详见 log.txt）")
            if result.get("undo_file"):
                summary_lines.append(f"• 原地改名撤销清单：{Path(str(result['undo_file'])).name}")

        ttk.Label(body, text="\n".join(summary_lines), justify="left", wraplength=480).pack(anchor="w")

        if failed_list:
            ttk.Label(body, text="失败原因摘要（完整记录见 log.txt）：", font=("Microsoft YaHei UI", 9, "bold")).pack(
                anchor="w", pady=(10, 4)
            )
            preview_err = "\n".join(f"- {name}：{reason}" for name, reason in failed_list[:6])
            if len(failed_list) > 6:
                preview_err += f"\n... 其余 {len(failed_list) - 6} 项请查看 log.txt"
            err_box = tk.Text(body, height=min(7, len(failed_list) + 1), width=62, wrap="word", bg="#FEF2F2", fg="#991B1B")
            err_box.insert("1.0", preview_err)
            err_box.configure(state="disabled")
            err_box.pack(fill="x")

        btn_row = ttk.Frame(body)
        btn_row.pack(fill="x", pady=(14, 0))
        if out_dir and os.path.exists(out_dir):
            ttk.Button(
                btn_row,
                text="打开输出文件夹",
                style="Accent.TButton",
                command=lambda: _open_path_in_explorer(out_dir),
            ).pack(side="left", padx=(0, 8))
        if log_file and os.path.exists(log_file):
            ttk.Button(btn_row, text="查看日志 (log.txt)", command=lambda: _open_path_in_explorer(log_file)).pack(
                side="left", padx=(0, 8)
            )
        ttk.Button(btn_row, text="确定", command=dlg.destroy).pack(side="right")

        dlg.update_idletasks()
        dw, dh = dlg.winfo_width(), dlg.winfo_height()
        rx = self.root.winfo_rootx() + (self.root.winfo_width() - dw) // 2
        ry = self.root.winfo_rooty() + (self.root.winfo_height() - dh) // 2
        dlg.geometry(f"+{max(0, rx)}+{max(0, ry)}")


def _notify_already_running() -> None:
    """使用原生 Win32 MessageBoxW 提示并尝试唤起已有窗口（不初始化 Tk，彻底避免 9MB 残留进程）。"""
    msg = f"{__app_name__} 已在运行中，请勿同时打开多个窗口。"
    if sys.platform == "win32":
        try:
            user32 = ctypes.WinDLL("user32", use_last_error=True)
            # 先尝试把已有主窗口置前
            user32.FindWindowW.argtypes = [ctypes.c_wchar_p, ctypes.c_wchar_p]
            user32.FindWindowW.restype = ctypes.wintypes.HWND
            existing_hwnd = user32.FindWindowW(None, __app_name__)
            if existing_hwnd:
                user32.ShowWindow.argtypes = [ctypes.wintypes.HWND, ctypes.c_int]
                user32.SetForegroundWindow.argtypes = [ctypes.wintypes.HWND]
                user32.ShowWindow(existing_hwnd, 9)  # SW_RESTORE
                user32.SetForegroundWindow(existing_hwnd)
            user32.MessageBoxW.argtypes = [
                ctypes.wintypes.HWND,
                ctypes.c_wchar_p,
                ctypes.c_wchar_p,
                ctypes.c_uint,
            ]
            user32.MessageBoxW.restype = ctypes.c_int
            user32.MessageBoxW(None, msg, "提示", 0x00000040 | 0x00040000)  # MB_ICONINFORMATION | MB_TOPMOST
            return
        except Exception:
            pass
    print(msg, file=sys.stderr)


def main() -> None:
    _enable_high_dpi()
    mutex = _acquire_single_instance_mutex()
    if mutex is False:
        _notify_already_running()
        sys.exit(0)
    try:
        root = tk.Tk()
        OfficeBatchApp(root)
        root.mainloop()
    finally:
        _release_single_instance_mutex(mutex)


if __name__ == "__main__":
    main()
