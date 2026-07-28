# -*- coding: utf-8 -*-
"""
Excel 简繁转换工具 v7.0
- GUI 界面：一键批量转换 Excel + 单条文字简繁转换
- 将 input 文件夹中的简体中文 Excel 转换为繁体中文（Big5），输出到 output
- 同时生成 Big5 编码的 CSV 文件（无引号，兼容 TipTop 粘贴）
- 单条文字输入实时转换为 Big5 繁体
"""

import os
import sys
import ctypes
import ctypes.wintypes as w
import threading
from pathlib import Path


def ensure_libs():
    """确保必要的库已安装"""
    missing = []
    try:
        import openpyxl
    except ImportError:
        missing.append("openpyxl")
    try:
        import zhconv
    except ImportError:
        missing.append("zhconv")

    if missing:
        import subprocess
        python = sys.executable
        for lib in missing:
            subprocess.check_call(
                [python, "-m", "pip", "install", lib, "-q", "--disable-pip-version-check"],
                stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL
            )
        # 重新导入
        for lib in missing:
            if lib == "openpyxl":
                import openpyxl
            elif lib == "zhconv":
                import zhconv


def s2t(text):
    """简体中文转繁体中文（台湾正体）"""
    import zhconv
    return zhconv.convert(text, 'zh-tw')


def verify_big5(text):
    """验证文本是否可正确编码为 Big5"""
    unencodable = []
    for ch in text:
        try:
            ch.encode('big5')
        except UnicodeEncodeError:
            if ch not in unencodable:
                unencodable.append(ch)
    return unencodable


def check_big5_file(filepath):
    """检查文件是否为有效 Big5 编码"""
    try:
        with open(filepath, 'rb') as f:
            raw = f.read()
        decoded = raw.decode('big5', errors='strict')
        re_encoded = decoded.encode('big5')
        return True if re_encoded == raw else False
    except Exception:
        return False


def copy_big5_bytes_to_clipboard(big5_bytes):
    """同时写入 CF_UNICODETEXT 和 CF_TEXT (Big5) 到剪贴板
    - CF_UNICODETEXT: Win11 等现代程序读取，显示正确的 Unicode 繁体字
    - CF_TEXT (Big5): TipTop 读取 CF_TEXT，获得原始 Big5 字节，100% 正确显示
    """
    import ctypes, ctypes.wintypes as w, time

    CF_UNICODETEXT = 13
    CF_TEXT = 1
    GMEM_MOVEABLE = 0x0002

    user32 = ctypes.WinDLL('user32', use_last_error=True)
    kernel32 = ctypes.WinDLL('kernel32', use_last_error=True)

    user32.OpenClipboard.argtypes = [w.HWND]
    user32.OpenClipboard.restype = w.BOOL
    user32.EmptyClipboard.restype = w.BOOL
    user32.SetClipboardData.argtypes = [w.UINT, w.HANDLE]
    user32.SetClipboardData.restype = w.HANDLE
    user32.CloseClipboard.restype = w.BOOL

    kernel32.GlobalAlloc.argtypes = [w.UINT, ctypes.c_size_t]
    kernel32.GlobalAlloc.restype = w.HGLOBAL
    kernel32.GlobalLock.argtypes = [w.HGLOBAL]
    kernel32.GlobalLock.restype = ctypes.c_void_p
    kernel32.GlobalUnlock.argtypes = [w.HGLOBAL]
    kernel32.GlobalUnlock.restype = w.BOOL

    try:
        text = big5_bytes.decode('big5')
    except Exception:
        return False

    utf16_data = text.encode('utf-16-le') + b'\x00\x00'
    big5_data = big5_bytes + b'\x00'

    # 重试机制：剪贴板可能被其他程序占用
    for _ in range(10):
        if user32.OpenClipboard(None):
            user32.EmptyClipboard()

            # 写入 CF_UNICODETEXT（供 Win11 程序读取）
            hMem1 = kernel32.GlobalAlloc(GMEM_MOVEABLE, len(utf16_data))
            if hMem1:
                pMem1 = kernel32.GlobalLock(hMem1)
                if pMem1:
                    ctypes.memmove(pMem1, utf16_data, len(utf16_data))
                    kernel32.GlobalUnlock(hMem1)
                    user32.SetClipboardData(CF_UNICODETEXT, hMem1)

            # 写入 CF_TEXT 并填入 Big5 原始字节（供 TipTop 读取）
            hMem2 = kernel32.GlobalAlloc(GMEM_MOVEABLE, len(big5_data))
            if hMem2:
                pMem2 = kernel32.GlobalLock(hMem2)
                if pMem2:
                    ctypes.memmove(pMem2, big5_data, len(big5_data))
                    kernel32.GlobalUnlock(hMem2)
                    user32.SetClipboardData(CF_TEXT, hMem2)

            user32.CloseClipboard()
            return True

        time.sleep(0.1)

    return False


def do_convert_one_excel(input_path, output_dir, log_callback):
    """转换单个 Excel 文件"""
    import openpyxl

    stem = input_path.stem
    file_output_dir = output_dir / stem
    log_callback(f"读取: {input_path.name}")
    wb = openpyxl.load_workbook(input_path)

    total_cells = 0
    converted_cells = 0
    all_sheet_data = []

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        max_col = ws.max_column
        log_callback(f"  工作表: {sheet_name} ({ws.max_row}行 x {max_col}列)")
        sheet_data = []

        for row_idx in range(1, ws.max_row + 1):
            row_data = []
            for col_idx in range(1, max_col + 1):
                cell = ws.cell(row_idx, col_idx)
                val = cell.value
                if val and isinstance(val, str):
                    total_cells += 1
                    converted = s2t(val)
                    if converted != val:
                        converted_cells += 1
                        cell.value = converted
                    row_data.append(str(converted))
                elif val is not None:
                    row_data.append(str(val))
                else:
                    row_data.append("")
            sheet_data.append(row_data)
        all_sheet_data.append((sheet_name, max_col, sheet_data))

    os.makedirs(file_output_dir, exist_ok=True)
    xlsx_path = file_output_dir / f"{stem}_Big5.xlsx"
    wb.save(xlsx_path)
    log_callback(f"  已保存: {xlsx_path.name} (文本单元格:{total_cells}, 转换:{converted_cells})")

    # 导出 CSV
    for sheet_name, max_col, sheet_data in all_sheet_data:
        csv_path = file_output_dir / f"{stem}_{sheet_name}_Big5.csv"
        lines = []
        for row in sheet_data:
            row = row[:max_col]
            while len(row) < max_col:
                row.append("")
            cells = [c.replace(",", "\uff0c") for c in row]
            lines.append(",".join(cells))
        content = "\r\n".join(lines) + "\r\n"

        unencodable = verify_big5(content)
        if unencodable:
            cleaned = []
            for ch in content:
                try:
                    ch.encode('big5')
                    cleaned.append(ch)
                except UnicodeEncodeError:
                    cleaned.append('?')
            content = "".join(cleaned)

        big5_bytes = content.encode('big5')
        with open(csv_path, 'wb') as f:
            f.write(big5_bytes)

        ok_flag = check_big5_file(csv_path)
        tag = "Big5 OK" if ok_flag else "Big5 FAIL"
        log_callback(f"  已保存: {csv_path.name} ({len(big5_bytes)}B, {len(lines)}行) [{tag}]")

    return True


def run_excel_convert(log_callback, done_callback):
    """后台线程：批量转换 input 中所有 Excel"""
    try:
        base_dir = Path(sys.executable).parent if getattr(sys, 'frozen', False) else Path(__file__).parent
        input_dir = base_dir / "input"
        output_dir = base_dir / "output"

        if not input_dir.exists():
            log_callback("[错误] 未找到 input 文件夹！")
            done_callback(False)
            return

        excel_files = []
        for ext in ["*.xlsx", "*.xls"]:
            for f in input_dir.glob(ext):
                if f.name not in [x.name for x in excel_files]:
                    excel_files.append(f)

        if not excel_files:
            log_callback("[错误] input 中没有 Excel 文件")
            done_callback(False)
            return

        log_callback(f"找到 {len(excel_files)} 个文件，开始转换...")
        ok = 0
        fail = 0
        for f in excel_files:
            try:
                do_convert_one_excel(f, output_dir, log_callback)
                ok += 1
            except Exception as e:
                fail += 1
                log_callback(f"  [失败] {f.name}: {e}")

        log_callback(f"完成！成功:{ok}, 失败:{fail}, 输出: {output_dir}")
        done_callback(True)
    except Exception as e:
        log_callback(f"[严重错误] {e}")
        done_callback(False)


def build_gui():
    """构建 tkinter GUI"""
    import tkinter as tk
    from tkinter import ttk, scrolledtext

    root = tk.Tk()
    root.title("Excel 简繁转换工具 v7.0  —  简体→繁体 (Big5)")
    root.geometry("680x700")
    root.resizable(True, True)

    # ====== 样式 ======
    style = ttk.Style()
    style.theme_use("clam")

    main_frame = ttk.Frame(root, padding=10)
    main_frame.pack(fill=tk.BOTH, expand=True)

    # ====== 标题 ======
    title_label = ttk.Label(
        main_frame,
        text="Excel 简繁转换工具  —  简体中文 → 繁体中文 (Big5)",
        font=("Microsoft YaHei", 12, "bold")
    )
    title_label.pack(pady=(0, 10))

    # ====== 上半部分：Excel 批量转换 ======
    excel_frame = ttk.LabelFrame(main_frame, text="Excel 批量转换", padding=8)
    excel_frame.pack(fill=tk.X, pady=(0, 8))

    desc_label = ttk.Label(
        excel_frame,
        text="将 input 文件夹中所有 .xlsx / .xls 转换为 Big5 繁体，输出到 output 文件夹。"
    )
    desc_label.pack(anchor=tk.W)

    btn_frame = ttk.Frame(excel_frame)
    btn_frame.pack(fill=tk.X, pady=(6, 0))

    convert_all_btn = ttk.Button(btn_frame, text="批量转换 input 中所有 Excel", width=30)
    convert_all_btn.pack(side=tk.LEFT, padx=(0, 10))

    progress_var = tk.StringVar(value="就绪")
    progress_label = ttk.Label(btn_frame, textvariable=progress_var, foreground="gray")
    progress_label.pack(side=tk.LEFT)

    # 日志区域
    log_area = scrolledtext.ScrolledText(
        excel_frame, height=10, font=("Consolas", 9), state=tk.DISABLED, wrap=tk.WORD
    )
    log_area.pack(fill=tk.BOTH, expand=True, pady=(6, 0))

    # ====== 下半部分：单条文字转换 ======
    text_frame = ttk.LabelFrame(main_frame, text="单条文字简→繁转换 (Big5)", padding=8)
    text_frame.pack(fill=tk.BOTH, expand=True)

    # 输入
    input_label = ttk.Label(text_frame, text="输入简体中文（GB2312）：")
    input_label.pack(anchor=tk.W)
    input_entry = ttk.Entry(text_frame, font=("Microsoft YaHei", 11))
    input_entry.pack(fill=tk.X, pady=(2, 8))

    # 转换按钮
    convert_text_btn = ttk.Button(text_frame, text="转换为繁体 Big5", width=20)
    convert_text_btn.pack(pady=(0, 8))

    # 输出
    output_label = ttk.Label(text_frame,
        text="TipTop 终端使用 Big5 编码，点击下方「复制到剪贴板」写入 Big5 字节，到 TipTop 直接粘贴：")
    output_label.pack(anchor=tk.W)
    output_text = tk.Text(text_frame, height=4, font=("SimSun", 11), wrap=tk.WORD)
    output_text.pack(fill=tk.BOTH, expand=True, pady=(2, 4))

    # 复制按钮 + Big5 hex
    bottom_frame = ttk.Frame(text_frame)
    bottom_frame.pack(fill=tk.X)

    copy_btn = ttk.Button(bottom_frame, text="复制到剪贴板", width=16)
    copy_btn.pack(side=tk.LEFT, padx=(0, 8))

    hex_label = ttk.Label(bottom_frame, text="Big5 Hex:")
    hex_label.pack(side=tk.LEFT)
    hex_var = tk.StringVar(value="")
    hex_display = ttk.Entry(
        bottom_frame, textvariable=hex_var, font=("Consolas", 9),
        state="readonly"
    )
    hex_display.pack(side=tk.LEFT, fill=tk.X, expand=True)

    # ====== 回调函数 ======

    _last_big5_bytes = b''  # 缓存最近一次转换的 Big5 原始字节，供复制使用

    def log(msg):
        """向日志区域追加文本"""
        log_area.config(state=tk.NORMAL)
        log_area.insert(tk.END, msg + "\n")
        log_area.see(tk.END)
        log_area.config(state=tk.DISABLED)

    def on_convert_all():
        """按钮：批量转换 Excel"""
        convert_all_btn.config(state=tk.DISABLED)
        convert_text_btn.config(state=tk.DISABLED)
        progress_var.set("转换中...")
        log_area.config(state=tk.NORMAL)
        log_area.delete("1.0", tk.END)
        log_area.config(state=tk.DISABLED)

        def done(success):
            root.after(0, lambda: convert_all_btn.config(state=tk.NORMAL))
            root.after(0, lambda: convert_text_btn.config(state=tk.NORMAL))
            root.after(0, lambda: progress_var.set("完成" if success else "出错"))

        threading.Thread(
            target=run_excel_convert,
            args=(log, done),
            daemon=True
        ).start()

    def on_convert_text(*args):
        """单条文字转换：简→繁 → Big5 编码 → 写入剪贴板
        TipTop 终端使用 Big5 编码，所以繁体字需用 Big5 编码
        """
        nonlocal _last_big5_bytes
        src = input_entry.get().strip()
        if not src:
            return

        # 简→繁 (Unicode 繁体)
        trad = s2t(src)

        try:
            big5_bytes = trad.encode('big5')
            # 在简中系统中直接显示正常繁体（因为输出框是 Unicode，不受编码影响）
            display_text = trad
        except Exception as e:
            display_text = f"转换失败: {e}"
            big5_bytes = b''

        _last_big5_bytes = big5_bytes

        output_text.delete("1.0", tk.END)
        output_text.insert("1.0", display_text)

        # 显示 Big5 hex
        if big5_bytes:
            hex_str = " ".join(f"{b:02X}" for b in big5_bytes)
        else:
            hex_str = ""
        hex_var.set(hex_str)

    def on_copy():
        """复制：通过 CF_TEXT 写入 Big5 原始字节，TipTop 粘贴即为正常繁体"""
        nonlocal _last_big5_bytes
        if not _last_big5_bytes:
            return
        ok = copy_big5_bytes_to_clipboard(_last_big5_bytes)
        copy_btn.config(text="已复制!" if ok else "失败")
        root.after(1500, lambda: copy_btn.config(text="复制到剪贴板"))

    def on_input_key(event):
        """输入框回车触发转换"""
        on_convert_text()

    convert_all_btn.config(command=on_convert_all)
    convert_text_btn.config(command=on_convert_text)
    copy_btn.config(command=on_copy)
    input_entry.bind("<Return>", on_input_key)

    root.mainloop()


if __name__ == "__main__":
    ensure_libs()
    build_gui()
