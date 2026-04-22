import tkinter as tk
from tkinter import messagebox
import subprocess
import sys
import os
import threading
import ctypes
import ctypes.wintypes

BASE = r"C:\Users\가영\Desktop\AI관련\달성율"

MES_SCRIPTS = {
    "재고\n다운로드":     os.path.join(BASE, "재고다운.py"),
    "일괄\n다운로드": os.path.join(BASE, "yuMES_Auto.py"),
    "전일\n다운로드": os.path.join(BASE, "yuMES_Auto_전일.py"),
    "기간별\n다운로드": os.path.join(BASE, "yuMES_Auto_조회기간지정.py"),
    "내보내기": os.path.join(BASE, "내보내기.py"),
}

EXCEL_SCRIPTS = {
    "실적":     os.path.join(BASE, "실적.py"),
    "비가동":   os.path.join(BASE, "비가동.py"),
    "재고":     os.path.join(BASE, "재고.py"),
    "체크시트": os.path.join(BASE, "체크시트.py"),
    "스크랩":   os.path.join(BASE, "생산스크랩현황.py"),
    "가동율":   os.path.join(BASE, "가동율.py"),
}

# 하위 호환성 유지
SCRIPTS = MES_SCRIPTS

BTN_COLOR  = "#555555"
BTN_ACTIVE = "#333333"
BTN_SHADOW = "#222222"
BG_COLOR   = "#f0f0f0"
FONT       = ("맑은 고딕", 12, "bold")


class _SHELLEXECUTEINFO(ctypes.Structure):
    _fields_ = [
        ("cbSize",         ctypes.wintypes.DWORD),
        ("fMask",          ctypes.wintypes.ULONG),
        ("hwnd",           ctypes.wintypes.HWND),
        ("lpVerb",         ctypes.c_wchar_p),
        ("lpFile",         ctypes.c_wchar_p),
        ("lpParameters",   ctypes.c_wchar_p),
        ("lpDirectory",    ctypes.c_wchar_p),
        ("nShow",          ctypes.c_int),
        ("hInstApp",       ctypes.wintypes.HINSTANCE),
        ("lpIDList",       ctypes.c_void_p),
        ("lpClass",        ctypes.c_wchar_p),
        ("hkeyClass",      ctypes.wintypes.HKEY),
        ("dwHotKey",       ctypes.wintypes.DWORD),
        ("hIconOrMonitor", ctypes.wintypes.HANDLE),
        ("hProcess",       ctypes.wintypes.HANDLE),
    ]

_SEE_MASK_NOCLOSEPROCESS = 0x00000040
_INFINITE = 0xFFFFFFFF


def _run_elevated_and_wait(path):
    """UAC 상승 포함 스크립트를 실행하고 완료까지 대기."""
    sei = _SHELLEXECUTEINFO()
    sei.cbSize = ctypes.sizeof(sei)
    sei.fMask = _SEE_MASK_NOCLOSEPROCESS
    sei.lpVerb = "runas"
    sei.lpFile = sys.executable
    sei.lpParameters = f'"{path}"'
    sei.nShow = 1
    if not ctypes.windll.shell32.ShellExecuteExW(ctypes.byref(sei)):
        raise RuntimeError(f"실행 실패 (오류 코드: {ctypes.GetLastError()})")
    ctypes.windll.kernel32.WaitForSingleObject(sei.hProcess, _INFINITE)
    ctypes.windll.kernel32.CloseHandle(sei.hProcess)


def run_script(path):
    if not os.path.exists(path):
        messagebox.showerror("파일 없음", f"파일을 찾을 수 없습니다:\n{path}")
        return
    subprocess.Popen([sys.executable, path])


def open_select_popup(parent, scripts: dict, title="실행 선택", needs_admin=False):
    """선택진행 팝업창 (MES / Excel 공용)"""
    popup = tk.Toplevel(parent)
    popup.title(title)
    popup.configure(bg="white")
    popup.resizable(False, False)
    popup.grab_set()

    # ── 검색창 ────────────────────────────────────
    search_var = tk.StringVar()
    search_entry = tk.Entry(
        popup, textvariable=search_var,
        font=("맑은 고딕", 10), relief="solid", bd=1
    )
    search_entry.insert(0, "검색")
    search_entry.config(fg="gray")
    search_entry.pack(fill="x", padx=6, pady=(6, 0), ipady=4)

    def on_focus_in(_):
        if search_entry.get() == "검색":
            search_entry.delete(0, "end")
            search_entry.config(fg="black")

    def on_focus_out(_):
        if search_entry.get() == "":
            search_entry.insert(0, "검색")
            search_entry.config(fg="gray")

    search_entry.bind("<FocusIn>",  on_focus_in)
    search_entry.bind("<FocusOut>", on_focus_out)

    # ── 리스트 프레임 ─────────────────────────────
    list_frame = tk.Frame(popup, bg="white", bd=1, relief="solid")
    list_frame.pack(fill="both", padx=6, pady=6)

    checks = {name: tk.BooleanVar(value=True) for name in scripts}
    all_var = tk.BooleanVar(value=True)
    item_widgets = {}

    def toggle_all():
        for var in checks.values():
            var.set(all_var.get())

    def update_all_var():
        all_var.set(all(v.get() for v in checks.values()))

    all_chk = tk.Checkbutton(
        list_frame, text="(모두 선택)", variable=all_var,
        command=toggle_all, bg="white", anchor="w",
        font=("맑은 고딕", 10), selectcolor="white"
    )
    all_chk.pack(fill="x", padx=4, pady=2)

    for name in scripts:
        chk = tk.Checkbutton(
            list_frame, text=name, variable=checks[name],
            command=update_all_var, bg="white", anchor="w",
            font=("맑은 고딕", 10), selectcolor="white"
        )
        chk.pack(fill="x", padx=16, pady=1)
        item_widgets[name] = chk

    # ── 검색 필터 ─────────────────────────────────
    def on_search(*_):
        keyword = search_var.get().strip()
        if keyword == "검색":
            keyword = ""
        for name, widget in item_widgets.items():
            if keyword.lower() in name.lower():
                widget.pack(fill="x", padx=16, pady=1)
            else:
                widget.pack_forget()

    search_var.trace_add("write", on_search)

    # ── 실행 버튼 ─────────────────────────────────
    def confirm():
        selected = [name for name, var in checks.items() if var.get()]
        if not selected:
            messagebox.showwarning("선택 없음", "실행할 항목을 하나 이상 선택하세요.", parent=popup)
            return
        popup.destroy()

        def sequential():
            for name in selected:
                path = scripts[name]
                if not os.path.exists(path):
                    messagebox.showerror("파일 없음", f"파일을 찾을 수 없습니다:\n{path}")
                    return
                try:
                    if needs_admin:
                        _run_elevated_and_wait(path)
                    else:
                        subprocess.Popen([sys.executable, path]).wait()
                except Exception as e:
                    messagebox.showerror("실행 오류", f"실행 중 오류가 발생했습니다:\n{e}")
                    return

        threading.Thread(target=sequential, daemon=True).start()

    tk.Button(
        popup, text="실행", command=confirm,
        bg=BTN_COLOR, activebackground=BTN_ACTIVE,
        fg="white", activeforeground="white",
        font=("맑은 고딕", 11, "bold"), height=1,
        relief="raised", bd=3,
        highlightbackground=BTN_SHADOW,
        cursor="hand2"
    ).pack(fill="x", padx=6, pady=(0, 8), ipady=4)


def make_btn(parent, text, command, width=12, height=2):
    btn = tk.Button(
        parent, text=text,
        bg=BTN_COLOR, activebackground=BTN_ACTIVE,
        fg="white", activeforeground="white",
        font=FONT, width=width, height=height,
        relief="raised", bd=3,
        highlightbackground=BTN_SHADOW,
        cursor="hand2"
    )
    btn.bind("<Button-1>", lambda _: command())
    return btn


def make_section(parent, label, scripts, btn_height=2, needs_admin=False):
    """MES 또는 Excel 섹션 프레임 생성"""
    SECTION_BG = "#e8e8e8"
    frame = tk.Frame(parent, bg=SECTION_BG, bd=1, relief="groove", padx=8, pady=6)

    # 섹션 제목
    tk.Label(frame, text=label, bg=SECTION_BG,
             font=("맑은 고딕", 11, "bold")).pack(pady=(2, 4))

    names = list(scripts.keys())

    # 1행: 첫 두 버튼
    row1 = tk.Frame(frame, bg=SECTION_BG)
    row1.pack(pady=4)
    for name in names[:2]:
        make_btn(row1, name, lambda p=scripts[name]: run_script(p), height=btn_height).pack(side="left", padx=6)

    # 2행: 나머지 두 버튼
    row2 = tk.Frame(frame, bg=SECTION_BG)
    row2.pack(pady=4)
    for name in names[2:4]:
        make_btn(row2, name, lambda p=scripts[name]: run_script(p), height=btn_height).pack(side="left", padx=6)

    # 3행: 5번째 버튼 이상 (있을 경우)
    if len(names) > 4:
        row3_extra = tk.Frame(frame, bg=SECTION_BG)
        row3_extra.pack(pady=4)
        for name in names[4:]:
            make_btn(row3_extra, name, lambda p=scripts[name]: run_script(p), height=btn_height).pack(side="left", padx=6)

    # 마지막 행: 선택진행 (남은 공간 모두 채우기)
    row_last = tk.Frame(frame, bg=SECTION_BG)
    row_last.pack(fill="both", expand=True, pady=(4, 2))
    tk.Button(
        row_last, text="선택진행",
        command=lambda: open_select_popup(parent, scripts, f"{label} 선택진행", needs_admin=needs_admin),
        bg=BTN_COLOR, activebackground=BTN_ACTIVE,
        fg="white", activeforeground="white",
        font=FONT,
        relief="raised", bd=3,
        highlightbackground=BTN_SHADOW,
        cursor="hand2"
    ).pack(fill="both", expand=True)

    return frame


def _run_mes_init():
    """yuMES_실행.py를 관리자 권한으로 실행하고 완료까지 대기. 오류 메시지 반환."""
    path = os.path.join(BASE, "yuMES_실행.py")
    if not os.path.exists(path):
        return f"파일을 찾을 수 없습니다:\n{path}"
    try:
        _run_elevated_and_wait(path)
        return None
    except Exception as e:
        return str(e)


def main():
    # ── yuMES 먼저 실행 ──────────────────────────────────
    loading = tk.Tk()
    loading.title("초기화 중...")
    loading.configure(bg=BG_COLOR)
    loading.resizable(False, False)
    tk.Label(
        loading, text="yuMES 실행 및 로그인 중...\n잠시 기다려 주세요.",
        bg=BG_COLOR, font=("맑은 고딕", 11), padx=30, pady=20
    ).pack()
    loading.update()

    mes_error = [None]

    def run_mes():
        mes_error[0] = _run_mes_init()
        loading.after(0, loading.destroy)

    threading.Thread(target=run_mes, daemon=True).start()
    loading.mainloop()

    if mes_error[0]:
        err_root = tk.Tk()
        err_root.withdraw()
        messagebox.showerror("MES 실행 오류", f"yuMES 실행 중 오류:\n{mes_error[0]}")
        err_root.destroy()
        return

    # ── 메인 팝업 ────────────────────────────────────────
    root = tk.Tk()
    root.title("Automation")
    root.configure(bg=BG_COLOR)
    root.resizable(False, False)

    container = tk.Frame(root, bg=BG_COLOR)
    container.pack(padx=12, pady=12)

    # MES 섹션
    mes_frame = make_section(container, "MES", MES_SCRIPTS, needs_admin=True)
    mes_frame.pack(side="left", padx=8, fill="both", expand=True)

    # Excel 섹션
    excel_frame = make_section(container, "Excel", EXCEL_SCRIPTS)
    excel_frame.pack(side="left", padx=8, fill="both", expand=True)

    root.mainloop()


if __name__ == "__main__":
    main()
