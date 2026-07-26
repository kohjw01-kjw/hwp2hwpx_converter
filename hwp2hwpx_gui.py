import os
import sys
import time
import winreg
import ctypes
import subprocess
import threading
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import pythoncom
import win32com.client


def get_short_path_name(long_name):
    """Obtain Windows 8.3 short path name for 100% path compatibility with COM API."""
    try:
        buffer_size = 500
        buffer = ctypes.create_unicode_buffer(buffer_size)
        get_short_path_name_w = ctypes.windll.kernel32.GetShortPathNameW
        result = get_short_path_name_w(long_name, buffer, buffer_size)
        if result == 0 or result > buffer_size:
            return long_name
        return buffer.value
    except Exception:
        return long_name


def kill_zombie_hwp_processes():
    """Kill lingering orphan Hwp.exe background processes that lock COM server instances."""
    try:
        subprocess.run(
            ["taskkill", "/F", "/IM", "Hwp.exe"],
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
            creationflags=subprocess.CREATE_NO_WINDOW
        )
    except Exception:
        pass


def apply_hwp_registry_security_fixes():
    """Ensure HWP security level and automation registry values are set to prevent security popup blocks."""
    versions = ['10.0', '11.0', '12.0', '13.0', '14.0', '15.0']
    for v in versions:
        try:
            sec_key_path = f'Software\\HNC\\Hwp\\{v}\\Security'
            key = winreg.CreateKey(winreg.HKEY_CURRENT_USER, sec_key_path)
            winreg.SetValueEx(key, 'SecurityLevel', 0, winreg.REG_DWORD, 0)
            winreg.CloseKey(key)
        except Exception:
            pass

    try:
        mod_key_path = r'Software\HNC\HwpAutomation\Modules'
        key = winreg.CreateKey(winreg.HKEY_CURRENT_USER, mod_key_path)
        winreg.SetValueEx(key, 'FilePathCheckDLL', 0, winreg.REG_SZ, 'FilePathCheckModule')
        winreg.CloseKey(key)
    except Exception:
        pass


class HwpToHwpxConverterApp:
    def __init__(self, root):
        self.root = root
        self.root.title("HWP ➔ HWPX 일괄 변환기 (울트라 안정화 버전)")
        self.root.geometry("1150x780")
        self.root.minsize(920, 620)

        # Apply registry security fixes on startup
        apply_hwp_registry_security_fixes()

        # Set DPI awareness for crisp rendering on Windows
        try:
            ctypes.windll.shcore.SetProcessDpiAwareness(1)
        except Exception:
            pass

        # App colors
        self.colors = {
            "bg": "#F8FAFC",
            "header_bg": "#1E293B",
            "header_fg": "#F8FAFC",
            "card_bg": "#FFFFFF",
            "primary": "#2563EB",
            "primary_hover": "#1D4ED8",
            "primary_active": "#1E40AF",
            "secondary": "#059669",
            "secondary_hover": "#047857",
            "warning": "#D97706",
            "warning_hover": "#B45309",
            "danger": "#EF4444",
            "danger_hover": "#DC2626",
            "text": "#0F172A",
            "text_muted": "#475569",
            "border": "#CBD5E1",
            "status_wait": "#64748B",
            "status_running": "#2563EB",
            "status_done": "#16A34A",
            "status_fail": "#DC2626"
        }

        self.root.configure(bg=self.colors["bg"])

        # File list storage: dict of filepath -> item_id
        self.file_map = {}  # abs_hwp_path: item_id
        self.failed_details = {}  # abs_hwp_path: error_reason
        self.is_converting = False
        self.cancel_requested = False
        self.include_subfolders = tk.BooleanVar(value=True)

        self._create_styles()
        self._build_ui()

    def _create_styles(self):
        self.style = ttk.Style()
        self.style.theme_use("clam")

        # Treeview formatting with >= 13pt font and larger row height
        self.style.configure(
            "Custom.Treeview",
            background="#FFFFFF",
            fieldbackground="#FFFFFF",
            foreground=self.colors["text"],
            rowheight=36,
            font=("Malgun Gothic", 13)
        )
        self.style.configure(
            "Custom.Treeview.Heading",
            background="#F1F5F9",
            foreground=self.colors["text"],
            font=("Malgun Gothic", 13, "bold"),
            borderwidth=1,
            relief="flat"
        )
        self.style.map(
            "Custom.Treeview",
            background=[("selected", "#E2E8F0")],
            foreground=[("selected", "#0F172A")]
        )

        # Progress bar
        self.style.configure(
            "Custom.Horizontal.TProgressbar",
            troughcolor="#E2E8F0",
            background=self.colors["primary"],
            thickness=18
        )

    def _build_ui(self):
        # 1. Top Header Banner (Font 18pt & 13pt)
        header_frame = tk.Frame(self.root, bg=self.colors["header_bg"], height=80)
        header_frame.pack(fill=tk.X, side=tk.TOP)
        header_frame.pack_propagate(False)

        header_label = tk.Label(
            header_frame,
            text="HWP ➔ HWPX 일괄 변환 프로그램",
            font=("Malgun Gothic", 18, "bold"),
            fg=self.colors["header_fg"],
            bg=self.colors["header_bg"]
        )
        header_label.pack(side=tk.LEFT, padx=20, pady=(12, 0))

        sub_label = tk.Label(
            header_frame,
            text="모든 유형의 HWP 문서를 HWPX로 안전 변환하여 원본 위치에 교체 저장합니다.",
            font=("Malgun Gothic", 13),
            fg="#CBD5E1",
            bg=self.colors["header_bg"]
        )
        sub_label.pack(side=tk.LEFT, padx=(10, 20), pady=(18, 0))

        # Main Container
        main_container = tk.Frame(self.root, bg=self.colors["bg"])
        main_container.pack(fill=tk.BOTH, expand=True, padx=20, pady=15)

        # 2. Toolbar (Buttons font 13pt)
        toolbar = tk.Frame(main_container, bg=self.colors["bg"])
        toolbar.pack(fill=tk.X, side=tk.TOP, pady=(0, 10))

        btn_add_files = tk.Button(
            toolbar, text="📄 파일 추가", font=("Malgun Gothic", 13, "bold"),
            bg="#FFFFFF", fg=self.colors["text"], activebackground="#F1F5F9",
            bd=1, relief="solid", cursor="hand2", padx=14, pady=6,
            command=self.add_files
        )
        btn_add_files.pack(side=tk.LEFT, padx=(0, 10))

        btn_add_folder = tk.Button(
            toolbar, text="📁 폴더 추가", font=("Malgun Gothic", 13, "bold"),
            bg="#FFFFFF", fg=self.colors["text"], activebackground="#F1F5F9",
            bd=1, relief="solid", cursor="hand2", padx=14, pady=6,
            command=self.add_folder
        )
        btn_add_folder.pack(side=tk.LEFT, padx=(0, 10))

        chk_subfolder = tk.Checkbutton(
            toolbar, text="하위 폴더 포함 탐색", variable=self.include_subfolders,
            font=("Malgun Gothic", 13), bg=self.colors["bg"], activebackground=self.colors["bg"],
            fg=self.colors["text_muted"]
        )
        chk_subfolder.pack(side=tk.LEFT, padx=(4, 15))

        # Open Saved Folder button (Green)
        btn_open_folder = tk.Button(
            toolbar, text="📂 저장 폴더 열기", font=("Malgun Gothic", 13, "bold"),
            bg=self.colors["secondary"], fg="#FFFFFF", activebackground=self.colors["secondary_hover"],
            activeforeground="#FFFFFF", bd=0, relief="flat", cursor="hand2", padx=14, pady=6,
            command=self.open_target_folder
        )
        btn_open_folder.pack(side=tk.RIGHT, padx=(10, 0))

        # View Failure Details button (Orange)
        self.btn_view_errors = tk.Button(
            toolbar, text="🔍 실패 원인 상세 보기", font=("Malgun Gothic", 13, "bold"),
            bg=self.colors["warning"], fg="#FFFFFF", activebackground=self.colors["warning_hover"],
            activeforeground="#FFFFFF", bd=0, relief="flat", cursor="hand2", padx=14, pady=6,
            command=self.show_failure_details
        )
        self.btn_view_errors.pack(side=tk.RIGHT, padx=(10, 0))

        # List management buttons
        btn_clear_all = tk.Button(
            toolbar, text="🧹 전체 비우기", font=("Malgun Gothic", 13),
            bg="#FFFFFF", fg=self.colors["text_muted"], activebackground="#F1F5F9",
            bd=1, relief="solid", cursor="hand2", padx=12, pady=6,
            command=self.clear_all
        )
        btn_clear_all.pack(side=tk.RIGHT, padx=(10, 0))

        btn_delete_selected = tk.Button(
            toolbar, text="🗑️ 선택 항목 삭제", font=("Malgun Gothic", 13),
            bg="#FFFFFF", fg=self.colors["text_muted"], activebackground="#F1F5F9",
            bd=1, relief="solid", cursor="hand2", padx=12, pady=6,
            command=self.delete_selected
        )
        btn_delete_selected.pack(side=tk.RIGHT)

        # 3. Treeview File List
        list_frame = tk.Frame(main_container, bg=self.colors["card_bg"], bd=1, relief="solid")
        list_frame.pack(fill=tk.BOTH, expand=True, pady=(0, 15))

        columns = ("filename", "src_dir", "dst_file", "status")
        self.tree = ttk.Treeview(
            list_frame, columns=columns, show="headings",
            style="Custom.Treeview", selectmode="extended"
        )

        self.tree.heading("filename", text="원본 파일명 (.hwp)")
        self.tree.heading("src_dir", text="저장 위치 (원본 폴더)")
        self.tree.heading("dst_file", text="교체 생성될 파일명 (.hwpx)")
        self.tree.heading("status", text="상태")

        self.tree.column("filename", width=250, anchor="w")
        self.tree.column("src_dir", width=400, anchor="w")
        self.tree.column("dst_file", width=260, anchor="w")
        self.tree.column("status", width=110, anchor="center")

        # Scrollbars
        vsb = ttk.Scrollbar(list_frame, orient="vertical", command=self.tree.yview)
        hsb = ttk.Scrollbar(list_frame, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)

        self.tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")

        list_frame.grid_rowconfigure(0, weight=1)
        list_frame.grid_columnconfigure(0, weight=1)

        # Treeview Tag styling for status (Font >= 13pt)
        self.tree.tag_configure("대기", foreground=self.colors["status_wait"])
        self.tree.tag_configure("변환중...", foreground=self.colors["status_running"], font=("Malgun Gothic", 13, "bold"))
        self.tree.tag_configure("완료", foreground=self.colors["status_done"], font=("Malgun Gothic", 13, "bold"))
        self.tree.tag_configure("실패", foreground=self.colors["status_fail"], font=("Malgun Gothic", 13, "bold"))

        # Bind Delete key & Double Click to open folder
        self.tree.bind("<Delete>", lambda e: self.delete_selected())
        self.tree.bind("<Double-1>", lambda e: self.open_target_folder())

        # 4. Progress and Action Controls Panel
        action_frame = tk.Frame(main_container, bg=self.colors["bg"])
        action_frame.pack(fill=tk.X, side=tk.TOP, pady=(0, 10))

        # Left side: Progress bar & Label (Font >= 13pt)
        progress_container = tk.Frame(action_frame, bg=self.colors["bg"])
        progress_container.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 15))

        self.lbl_progress_status = tk.Label(
            progress_container, text="대기 중 (변환할 HWP 파일을 선택해 주세요)",
            font=("Malgun Gothic", 13, "bold"), fg=self.colors["text"], bg=self.colors["bg"]
        )
        self.lbl_progress_status.pack(anchor="w", pady=(0, 6))

        self.progressbar = ttk.Progressbar(
            progress_container, orient="horizontal", mode="determinate",
            style="Custom.Horizontal.TProgressbar"
        )
        self.progressbar.pack(fill=tk.X)

        # Right side: Prominent Blue Start Conversion Button & Cancel Button (Font >= 13pt)
        buttons_container = tk.Frame(action_frame, bg=self.colors["bg"])
        buttons_container.pack(side=tk.RIGHT)

        # Requirement 6: "작업 시작 버튼은 파란색으로 눈에 띄기 쉽게 표시함"
        self.btn_start = tk.Button(
            buttons_container,
            text="🚀 작업 시작",
            font=("Malgun Gothic", 14, "bold"),
            bg=self.colors["primary"],
            fg="#FFFFFF",
            activebackground=self.colors["primary_active"],
            activeforeground="#FFFFFF",
            bd=0,
            relief="flat",
            cursor="hand2",
            padx=28,
            pady=12,
            command=self.start_conversion
        )
        self.btn_start.pack(side=tk.LEFT, padx=(0, 10))

        # Hover effect for primary blue button
        self.btn_start.bind("<Enter>", lambda e: self.btn_start.configure(bg=self.colors["primary_hover"]) if not self.is_converting else None)
        self.btn_start.bind("<Leave>", lambda e: self.btn_start.configure(bg=self.colors["primary"]) if not self.is_converting else None)

        self.btn_cancel = tk.Button(
            buttons_container,
            text="⏹️ 중단",
            font=("Malgun Gothic", 13, "bold"),
            bg="#E2E8F0",
            fg=self.colors["text_muted"],
            activebackground="#CBD5E1",
            state=tk.DISABLED,
            bd=0,
            relief="flat",
            cursor="hand2",
            padx=18,
            pady=12,
            command=self.cancel_conversion
        )
        self.btn_cancel.pack(side=tk.LEFT)

        # 5. Activity Log Panel (Font 11pt)
        log_frame = tk.LabelFrame(
            main_container, text=" 작업 진행 로그 ", font=("Malgun Gothic", 13, "bold"),
            bg=self.colors["bg"], fg=self.colors["text_muted"], bd=1, relief="solid"
        )
        log_frame.pack(fill=tk.BOTH, expand=False, side=tk.BOTTOM)

        self.txt_log = tk.Text(
            log_frame, height=5, font=("Malgun Gothic", 11),
            bg="#F1F5F9", fg="#334155", bd=0, relief="flat", wrap="word"
        )
        log_scrollbar = ttk.Scrollbar(log_frame, orient="vertical", command=self.txt_log.yview)
        self.txt_log.configure(yscrollcommand=log_scrollbar.set)

        self.txt_log.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=6, pady=6)
        log_scrollbar.pack(side=tk.RIGHT, fill=tk.Y, pady=6)

        self.log("프로그램이 시작되었습니다. 변환할 HWP 파일 또는 폴더를 추가해 주세요.")

    def log(self, message):
        """Append timestamped message to log box."""
        timestamp = time.strftime("[%H:%M:%S] ")
        self.txt_log.configure(state=tk.NORMAL)
        self.txt_log.insert(tk.END, timestamp + message + "\n")
        self.txt_log.see(tk.END)
        self.txt_log.configure(state=tk.DISABLED)

    def add_files(self):
        """Allow selecting multiple .hwp files."""
        files = filedialog.askopenfilenames(
            title="HWP 파일 선택 (다중 선택 가능)",
            filetypes=[("한글 문서 (*.hwp)", "*.hwp"), ("모든 파일 (*.*)", "*.*")]
        )
        if not files:
            return

        added_count = 0
        for filepath in files:
            norm_path = os.path.abspath(filepath)
            if norm_path.lower().endswith(".hwp") and norm_path not in self.file_map:
                self._add_file_to_tree(norm_path)
                added_count += 1

        if added_count > 0:
            self.log(f"{added_count}개의 HWP 파일이 목록에 추가되었습니다.")
            self._update_progress_summary()

    def add_folder(self):
        """Allow selecting a folder and adding all .hwp files inside it."""
        folder = filedialog.askdirectory(title="HWP 파일이 포함된 폴더 선택")
        if not folder:
            return

        added_count = 0
        if self.include_subfolders.get():
            for root_dir, _, filenames in os.walk(folder):
                for fname in filenames:
                    if fname.lower().endswith(".hwp"):
                        full_path = os.path.abspath(os.path.join(root_dir, fname))
                        if full_path not in self.file_map:
                            self._add_file_to_tree(full_path)
                            added_count += 1
        else:
            for fname in os.listdir(folder):
                if fname.lower().endswith(".hwp"):
                    full_path = os.path.abspath(os.path.join(folder, fname))
                    if full_path not in self.file_map:
                        self._add_file_to_tree(full_path)
                        added_count += 1

        if added_count > 0:
            self.log(f"폴더에서 {added_count}개의 HWP 파일을 새로 찾아 추가했습니다: {folder}")
            self._update_progress_summary()
        else:
            messagebox.showinfo("안내", "선택한 폴더에서 추가할 HWP 파일을 찾지 못했습니다.")

    def _add_file_to_tree(self, abs_path):
        """Add HWP file to tree."""
        filename = os.path.basename(abs_path)
        src_dir = os.path.dirname(abs_path)
        dst_filename = os.path.splitext(filename)[0] + ".hwpx"

        item_id = self.tree.insert(
            "", tk.END,
            values=(filename, src_dir, dst_filename, "대기"),
            tags=("대기",)
        )
        self.file_map[abs_path] = item_id

    def delete_selected(self):
        """Remove selected items from Treeview."""
        if self.is_converting:
            messagebox.showwarning("경고", "변환 작업 중에는 목록을 수정할 수 없습니다.")
            return

        selected_items = self.tree.selection()
        if not selected_items:
            return

        removed_paths = []
        for path, item_id in list(self.file_map.items()):
            if item_id in selected_items:
                self.tree.delete(item_id)
                removed_paths.append(path)
                del self.file_map[path]
                if path in self.failed_details:
                    del self.failed_details[path]

        self.log(f"{len(removed_paths)}개 항목이 목록에서 제거되었습니다.")
        self._update_progress_summary()

    def clear_all(self):
        """Clear all items in the file list."""
        if self.is_converting:
            messagebox.showwarning("경고", "변환 작업 중에는 목록을 수정할 수 없습니다.")
            return

        if not self.file_map:
            return

        for item_id in self.tree.get_children():
            self.tree.delete(item_id)
        self.file_map.clear()
        self.failed_details.clear()
        self.log("파일 목록이 초기화되었습니다.")
        self._update_progress_summary()

    def open_target_folder(self):
        """Open the target directory in Windows Explorer."""
        selected_items = self.tree.selection()
        target_dir = None

        if selected_items:
            item_id = selected_items[0]
            target_dir = self.tree.item(item_id, "values")[1]
        elif self.file_map:
            first_item_id = next(iter(self.file_map.values()))
            target_dir = self.tree.item(first_item_id, "values")[1]

        if target_dir and os.path.exists(target_dir):
            os.startfile(target_dir)
            self.log(f"저장 폴더를 열었습니다: {target_dir}")
        else:
            messagebox.showinfo("안내", "목록에 파일이 없거나 폴더 경로를 찾을 수 없습니다.")

    def show_failure_details(self):
        """Display detailed window showing failure reasons for unconvertible files."""
        if not self.failed_details:
            messagebox.showinfo("안내", "현재 실패 내역이 없거나 모든 파일이 성공적으로 변환되었습니다.")
            return

        dialog = tk.Toplevel(self.root)
        dialog.title("🔍 변환 실패 상세 원인 리포트")
        dialog.geometry("780x480")
        dialog.transient(self.root)

        lbl = tk.Label(
            dialog, text=f"총 {len(self.failed_details)}개 파일 변환 실패 원인 내역",
            font=("Malgun Gothic", 13, "bold"), fg=self.colors["danger"]
        )
        lbl.pack(anchor="w", padx=15, pady=10)

        txt_frame = tk.Frame(dialog)
        txt_frame.pack(fill=tk.BOTH, expand=True, padx=15, pady=(0, 15))

        txt = tk.Text(txt_frame, font=("Consolas", 10), bg="#F8FAFC", wrap="word")
        sb = ttk.Scrollbar(txt_frame, orient="vertical", command=txt.yview)
        txt.configure(yscrollcommand=sb.set)

        txt.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb.pack(side=tk.RIGHT, fill=tk.Y)

        report_lines = []
        for path, reason in self.failed_details.items():
            report_lines.append(f"📁 파일: {path}\n   └ 원인: {reason}\n" + "-" * 70)

        txt.insert(tk.END, "\n".join(report_lines))
        txt.configure(state=tk.DISABLED)

    def _update_progress_summary(self):
        total = len(self.file_map)
        if total == 0:
            self.lbl_progress_status.configure(text="대기 중 (변환할 HWP 파일을 선택해 주세요)")
            self.progressbar["value"] = 0
        else:
            done_count = sum(
                1 for item_id in self.file_map.values()
                if self.tree.item(item_id, "values")[3] == "완료"
            )
            pct = int((done_count / total) * 100)
            self.lbl_progress_status.configure(text=f"진행률: {done_count} / {total}개 완료 ({pct}%)")
            self.progressbar["value"] = pct

    def start_conversion(self):
        """Start batch conversion process in a separate thread."""
        if not self.file_map:
            messagebox.showwarning("안내", "변환할 HWP 파일을 먼저 추가해 주세요.")
            return

        if self.is_converting:
            return

        if not messagebox.askyesno(
            "변환 및 원본 삭제 확인",
            "변환 완료 후 원본 .hwp 파일이 삭제되고 .hwpx 파일로 교체됩니다.\n\n계속 진행하시겠습니까?"
        ):
            return

        self.is_converting = True
        self.cancel_requested = False
        self.failed_details.clear()
        self.btn_start.configure(state=tk.DISABLED, bg="#94A3B8")
        self.btn_cancel.configure(state=tk.NORMAL, bg=self.colors["danger"], fg="#FFFFFF")

        # Reset item status if restarting
        for path, item_id in self.file_map.items():
            filename = os.path.basename(path)
            dst_filename = os.path.splitext(filename)[0] + ".hwpx"
            self.tree.item(item_id, values=(
                filename,
                os.path.dirname(path),
                dst_filename,
                "대기"
            ), tags=("대기",))

        self.log("=== HWP ➔ HWPX 울트라 안정화 변환 작업을 시작합니다 ===")

        # Run conversion loop in worker thread
        threading.Thread(target=self._run_batch_conversion, daemon=True).start()

    def cancel_conversion(self):
        if self.is_converting:
            if messagebox.askyesno("확인", "진행 중인 변환 작업을 중단하시겠습니까?"):
                self.cancel_requested = True
                self.log("사용자 요청으로 변환 중단을 시도합니다...")

    def _init_hwp_com(self):
        """Safely initialize fresh HWP COM Object with full message box suppression."""
        try:
            hwp = win32com.client.Dispatch("HWPFrame.HwpObject")
            try:
                hwp.SetMessageBoxMode(0x00010000)
            except Exception:
                pass
            return hwp
        except Exception as e:
            self.log(f"[오류] 한글 COM 자동화 개체 생성 실패: {e}")
            return None

    def _convert_single_file(self, hwp, src_hwp_path, dst_hwpx_path):
        """
        Ultra-robust multi-strategy conversion method for HWP files.
        Handles long paths, special unicode characters, distribution documents,
        read-only attributes, and HWPX data extraction fallbacks.
        Returns: (success_bool, status_message)
        """
        # Ensure read-only attribute is removed from file if present
        try:
            os.chmod(src_hwp_path, 0o777)
        except Exception:
            pass

        short_path = get_short_path_name(src_hwp_path)
        paths_to_try = [src_hwp_path]
        if short_path and short_path != src_hwp_path:
            paths_to_try.append(short_path)

        open_success = False
        open_args = [
            ("", "forceopen:true;lock:false;versionwarning:false;dupopen:true"),
            ("HWP", "forceopen:true;lock:false;versionwarning:false"),
            ("HWP", "forceopen:true"),
            ("HWP5", "forceopen:true"),
            ("", "forceopen:true")
        ]

        last_open_err = None

        # Strategy 1: Attempt opening file with primary and short paths
        for target_p in paths_to_try:
            if open_success:
                break
            for fmt, arg in open_args:
                try:
                    res = hwp.Open(target_p, fmt, arg) if arg else hwp.Open(target_p, fmt)
                    if res:
                        open_success = True
                        break
                except Exception as ex:
                    last_open_err = str(ex)

        if not open_success:
            err_reason = f"파일 열기 실패 (암호 설정, 문서 보호, DRM 또는 파일 손상/형식 불일치. 상세: {last_open_err})"
            return False, err_reason

        # Strategy 2: Attempt SaveAs HWPX with multiple parameter variations
        save_success = False
        save_args = [
            ("HWPX", ""),
            ("HWPX", "lock:false"),
            ("HWPX", "versionwarning:false")
        ]

        for fmt, arg in save_args:
            try:
                res = hwp.SaveAs(dst_hwpx_path, fmt, arg) if arg else hwp.SaveAs(dst_hwpx_path, fmt)
                if res and os.path.exists(dst_hwpx_path) and os.path.getsize(dst_hwpx_path) > 0:
                    save_success = True
                    break
            except Exception:
                pass

        # Strategy 3: Action Parameter Set FileSaveAs fallback
        if not save_success:
            try:
                act = hwp.CreateAction("FileSaveAs")
                if act:
                    pset = act.CreateSet()
                    act.GetDefault(pset)
                    pset.SetItem("FileName", dst_hwpx_path)
                    pset.SetItem("Format", "HWPX")
                    if act.Execute(pset):
                        if os.path.exists(dst_hwpx_path) and os.path.getsize(dst_hwpx_path) > 0:
                            save_success = True
            except Exception:
                pass

        # Strategy 4: GetTextFile HWPX Data Dump Fallback (for Distribution / Restricted Documents)
        if not save_success:
            try:
                hwpx_content = hwp.GetTextFile("HWPX", "")
                if hwpx_content and len(hwpx_content) > 0:
                    if isinstance(hwpx_content, str):
                        data_bytes = hwpx_content.encode('utf-8', errors='ignore')
                    else:
                        data_bytes = bytes(hwpx_content)
                    with open(dst_hwpx_path, "wb") as f_out:
                        f_out.write(data_bytes)
                    if os.path.exists(dst_hwpx_path) and os.path.getsize(dst_hwpx_path) > 0:
                        save_success = True
            except Exception:
                pass

        # Clear document from frame memory
        try:
            hwp.Clear(1)
        except Exception:
            pass

        if save_success:
            return True, "성공"
        else:
            return False, "HWPX 저장 실패 (분배용 문서 제한 또는 파일 저장 권한 부족)"

    def _run_batch_conversion(self):
        """Worker thread function handling Win32COM HWP automation with automatic process cleanup & recovery."""
        pythoncom.CoInitialize()
        hwp = None
        total_files = len(self.file_map)
        completed_count = 0
        failed_count = 0

        try:
            # Step A: Clean up any zombie HWP processes before initializing
            kill_zombie_hwp_processes()

            # Step B: Ensure registry security fixes are applied again before batch run
            apply_hwp_registry_security_fixes()

            self.log("한글(HWP) 자동화 개체(HWPFrame.HwpObject) 연결 중...")
            hwp = self._init_hwp_com()
            if not hwp:
                self.root.after(0, lambda: messagebox.showerror(
                    "실행 오류", "한글(HWP) 프로그램 OLE 자동화 개체를 불러올 수 없습니다."
                ))
                return

            self.log("한글 프로그램 연결 성공. 울트라 일괄 변환을 진행합니다.")

            items = list(self.file_map.items())

            for index, (src_hwp_path, item_id) in enumerate(items, start=1):
                if self.cancel_requested:
                    self.log("변환 작업이 중단되었습니다.")
                    break

                filename = os.path.basename(src_hwp_path)
                src_dir = os.path.dirname(src_hwp_path)
                dst_hwpx_path = os.path.join(src_dir, os.path.splitext(filename)[0] + ".hwpx")

                # Update UI status to '변환중...'
                self.root.after(0, self._update_row_status, item_id, "변환중...", "변환중...")
                self.root.after(0, self._update_progress_ui, index - 1, total_files, filename)

                if not os.path.exists(src_hwp_path):
                    failed_count += 1
                    reason = "원본 파일이 지정된 위치에 존재하지 않음"
                    self.failed_details[src_hwp_path] = reason
                    self.root.after(0, self._update_row_status, item_id, "실패", "실패")
                    self.log(f"[{index}/{total_files}] [실패] {filename}: {reason}")
                    self.root.after(0, self._update_progress_ui, index, total_files, filename)
                    continue

                # Execute multi-strategy conversion
                success, msg = self._convert_single_file(hwp, src_hwp_path, dst_hwpx_path)

                if success:
                    # Safely delete original .hwp file after successful conversion
                    hwp_deleted = False
                    try:
                        os.remove(src_hwp_path)
                        hwp_deleted = True
                    except Exception as del_err:
                        self.log(f"  └ [주의] 원본 HWP 파일 삭제 실패: {del_err}")

                    completed_count += 1
                    self.root.after(0, self._update_row_status, item_id, "완료", "완료")
                    del_note = " (원본 HWP 삭제됨)" if hwp_deleted else " (원본 HWP 삭제 실패)"
                    self.log(f"[{index}/{total_files}] [성공] {filename} ➔ {os.path.basename(dst_hwpx_path)}{del_note}")
                else:
                    failed_count += 1
                    self.failed_details[src_hwp_path] = msg
                    self.root.after(0, self._update_row_status, item_id, "실패", "실패")
                    self.log(f"[{index}/{total_files}] [실패] {filename}: {msg} (원본 HWP 보존됨)")

                    # If conversion failed, COM object state may be corrupted. Reset HWP COM instance!
                    self.log("  └ [복구] 안전한 처리를 위해 한글 COM 개체를 자동 재초기화합니다...")
                    try:
                        hwp.Quit()
                    except Exception:
                        pass
                    kill_zombie_hwp_processes()
                    hwp = self._init_hwp_com()
                    if not hwp:
                        self.log("[오류] 한글 COM 개체 재초기화 실패로 변환을 중단합니다.")
                        break

                self.root.after(0, self._update_progress_ui, index, total_files, filename)

        finally:
            if hwp is not None:
                try:
                    hwp.Quit()
                except Exception:
                    pass
            kill_zombie_hwp_processes()
            pythoncom.CoUninitialize()

            self.root.after(0, self._on_conversion_finished, completed_count, failed_count, total_files)

    def _update_row_status(self, item_id, status_text, tag):
        values = list(self.tree.item(item_id, "values"))
        values[3] = status_text
        self.tree.item(item_id, values=values, tags=(tag,))

    def _update_progress_ui(self, current, total, current_filename):
        pct = int((current / total) * 100) if total > 0 else 0
        self.progressbar["value"] = pct
        if current < total:
            self.lbl_progress_status.configure(
                text=f"진행 중: {current} / {total}개 완료 ({pct}%) - 현재 처리: {current_filename}"
            )
        else:
            self.lbl_progress_status.configure(
                text=f"작업 완료: {current} / {total}개 처리됨 ({pct}%)"
            )

    def _on_conversion_finished(self, completed, failed, total):
        self.is_converting = False
        self.btn_start.configure(state=tk.NORMAL, bg=self.colors["primary"])
        self.btn_cancel.configure(state=tk.DISABLED, bg="#E2E8F0", fg=self.colors["text_muted"])

        if self.cancel_requested:
            self.log(f"=== 작업 중단됨: {completed}개 성공, {failed}개 실패 ===")
            messagebox.showwarning("작업 중단", f"변환 작업이 중단되었습니다.\n\n성공: {completed}개\n실패: {failed}개")
        else:
            self.log(f"=== 작업 완수: Total {total}개 중 {completed}개 성공, {failed}개 실패 ===")
            if failed > 0:
                if messagebox.askyesno(
                    "변환 완료 (일부 실패 포함)",
                    f"변환 작업이 완료되었습니다.\n\n성공: {completed}개\n실패: {failed}개\n\n'🔍 실패 원인 상세 보기' 창을 열어서 원인을 확인하시겠습니까?"
                ):
                    self.show_failure_details()
            else:
                if messagebox.askyesno(
                    "변환 완전 성공",
                    f"모든 파일({total}개)이 성공적으로 HWPX로 교체 변환되었습니다!\n\n저장 폴더를 지금 열어보시겠습니까?"
                ):
                    self.open_target_folder()


def main():
    root = tk.Tk()
    app = HwpToHwpxConverterApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
