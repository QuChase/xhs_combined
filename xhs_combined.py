#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
小红书聚光 - 合并版工具
整合了「30天搜索指数查询」和「关键词趋势查询」两个功能
"""

import asyncio
import io
import os
import re
import socket
import subprocess
import sys
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from datetime import datetime

# ─── 路径设置 ──────────────────────────────────────────────
SCRIPT_DIR = Path(__file__).parent
TEMPLATES_DIR = SCRIPT_DIR / "templates"
EXCEL_30DAY_DEFAULT = str(TEMPLATES_DIR / "template_30day.xlsx")
EXCEL_TREND_DEFAULT = str(TEMPLATES_DIR / "template_trend.xlsx")
CDP_PORT = 9222
CDP_URL = f"http://localhost:{CDP_PORT}"
USER_DATA_DIR = str(Path.home() / "workbuddy-edge-profile")

# ─── 默认等待时间（毫秒） - 30天搜索指数专用 ──────────────
DEFAULT_WAIT_TIMES_30DAY = {
    "page_reload": 2000,
    "escape_key": 500,
    "input_activate": 500,
    "clear_input": 500,
    "type_char": 40,
    "type_done": 500,
    "enter_key": 500,
    "funnel_hover": 10,
    "table_read": 2000,
}

WAIT_TIME_LABELS_30DAY = {
    "page_reload":      ("页面重新加载",       "每次查询前刷新页面的等待时间"),
    "escape_key":       ("Escape 键间隔",      "按下 Escape 键后的等待时间"),
    "input_activate":   ("激活输入框",         "点击关键词输入框后的等待时间"),
    "clear_input":      ("清空输入框",         "清空输入框内容后的等待时间"),
    "type_char":        ("逐字输入延迟",       "每个字符的输入间隔（模拟人工输入）"),
    "type_done":        ("输入完成等待",       "关键词输入完成后的等待时间"),
    "enter_key":        ("Enter 键后等待",     "按下 Enter 键后的等待时间"),
    "funnel_hover":     ("漏斗悬停等待",       "悬停漏斗图标后等待筛选弹窗出现"),
    "table_read":       ("表格读取等待",       "等待筛选表格数据完全加载"),
}

# ─── 默认等待时间（毫秒） - 趋势查询专用 ──────────────────
DEFAULT_WAIT_TIMES_TREND = {
    "page_reload": 2000,
    "escape_key": 500,
    "input_activate": 500,
    "clear_input": 500,
    "type_char": 40,
    "type_done": 500,
    "enter_key": 500,
    "close_dropdown_1": 500,
    "close_dropdown_2": 800,
    "link_scroll": 500,
    "link_click": 800,
    "date_set": 500,
    "drawer_load": 2000,
    "popup_close_1": 500,
    "popup_close_2": 500,
}

WAIT_TIME_LABELS_TREND = {
    "page_reload":      ("页面重新加载",       "每次查询前刷新页面的等待时间"),
    "escape_key":       ("Escape 键间隔",      "按下 Escape 键后的等待时间"),
    "input_activate":   ("激活输入框",         "点击关键词输入框后的等待时间"),
    "clear_input":      ("清空输入框",         "清空输入框内容后的等待时间"),
    "type_char":        ("逐字输入延迟",       "每个字符的输入间隔（模拟人工输入）"),
    "type_done":        ("输入完成等待",       "关键词输入完成后的等待时间"),
    "enter_key":        ("Enter 键后等待",     "按下 Enter 键后的等待时间"),
    "close_dropdown_1": ("关闭下拉框(第1次)",  "第1次点击空白区域关闭搜索历史的等待"),
    "close_dropdown_2": ("关闭下拉框(第2次)",  "第2次点击确保下拉框完全关闭的等待"),
    "link_scroll":      ("滚动到链接",         "关键词链接滚动到可视区域后的等待"),
    "link_click":       ("点击链接后等待",     "点击关键词链接后等待数据趋势抽屉弹出"),
    "date_set":         ("设置日期后等待",     "通过 JS 设置日期后的等待时间"),
    "drawer_load":      ("抽屉加载等待",       "数据趋势抽屉完全展开的等待时间"),
    "popup_close_1":    ("关闭弹窗(第1次)",    "第1次按 Escape 关闭弹窗的等待"),
    "popup_close_2":    ("关闭弹窗(第2次)",    "第2次按 Escape 确保弹窗关闭的等待"),
}


class WaitTimeSettingsDialog:
    """等待时间设置对话框"""

    def __init__(self, parent, wait_times, labels, defaults, title="等待时间设置"):
        self.result = None
        self.entries = {}
        self.labels = labels
        self.defaults = defaults
        self.title = title

        self.dialog = tk.Toplevel(parent)
        self.dialog.title(title)
        item_count = len(wait_times)
        height = min(580, 220 + item_count * 32)
        self.dialog.geometry(f"620x{height}")
        self.dialog.resizable(False, False)
        self.dialog.transient(parent)
        self.dialog.grab_set()

        self._build_ui(wait_times)

        self.dialog.update_idletasks()
        x = parent.winfo_rootx() + (parent.winfo_width() - 620) // 2
        y = parent.winfo_rooty() + (parent.winfo_height() - height) // 2
        self.dialog.geometry(f"+{max(x,0)}+{max(y,0)}")

        self.dialog.wait_window()

    def _build_ui(self, wait_times):
        tk.Label(
            self.dialog, text="每步操作等待时间设置（单位：毫秒）",
            font=("微软雅黑", 12, "bold")
        ).pack(pady=(10, 5))

        tk.Label(
            self.dialog, text="数值越大越稳定，但整体耗时更长；配置较低的电脑建议适当增大",
            font=("微软雅黑", 9), fg="gray"
        ).pack(pady=(0, 8))

        canvas = tk.Canvas(self.dialog, borderwidth=0, highlightthickness=0)
        scrollbar = ttk.Scrollbar(self.dialog, orient="vertical", command=canvas.yview)
        scroll_frame = tk.Frame(canvas)

        scroll_frame.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=scroll_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)

        canvas.pack(side="left", fill="both", expand=True, padx=(10, 0))
        scrollbar.pack(side="right", fill="y", padx=(0, 10))

        for key, value in wait_times.items():
            if key not in self.labels:
                continue
            label_text, tooltip = self.labels[key]
            row = tk.Frame(scroll_frame)
            row.pack(fill="x", padx=10, pady=3)

            lbl = tk.Label(row, text=label_text, width=18, anchor="w", font=("微软雅黑", 9))
            lbl.pack(side="left")

            entry = tk.Entry(row, width=10, font=("Consolas", 10))
            entry.insert(0, str(value))
            entry.pack(side="left", padx=(5, 5))
            self.entries[key] = entry

            unit = tk.Label(row, text="ms", width=4, fg="gray", font=("微软雅黑", 9))
            unit.pack(side="left")

            if tooltip:
                tip = tk.Label(row, text=tooltip, fg="#888", font=("微软雅黑", 8))
                tip.pack(side="left", padx=(5, 0))

        btn_container = tk.Frame(self.dialog)
        btn_container.pack(side="bottom", fill="x", padx=20, pady=10)

        top_btn_frame = tk.Frame(btn_container)
        top_btn_frame.pack(fill="x", pady=(0, 5))
        tk.Button(
            top_btn_frame, text="恢复默认", command=lambda: self._reset_defaults(),
            font=("微软雅黑", 9), width=10
        ).pack(side="right", padx=(0, 20))

        bottom_btn_frame = tk.Frame(btn_container)
        bottom_btn_frame.pack(fill="x")

        tk.Button(
            bottom_btn_frame, text="保存设置", command=self._on_ok,
            font=("微软雅黑", 11, "bold"), bg="#4CAF50", fg="white",
            width=14, height=1, relief="raised", cursor="hand2"
        ).pack(side="right", padx=(10, 20))

    def _reset_defaults(self):
        for key, entry in self.entries.items():
            entry.delete(0, tk.END)
            entry.insert(0, str(self.defaults.get(key, 500)))

    def _on_ok(self):
        result = {}
        for key, entry in self.entries.items():
            try:
                val = int(entry.get().strip())
                if val < 0:
                    raise ValueError
                result[key] = val
            except ValueError:
                label_text = self.labels.get(key, (key, ""))[0]
                messagebox.showwarning(
                    "输入错误",
                    f"'{label_text}' 的值必须是非负整数",
                    parent=self.dialog
                )
                return
        self.result = result
        self.dialog.destroy()


class BaseTabFrame(ttk.Frame):
    """选项卡基类"""

    def __init__(self, parent, main_app, tab_name, default_template_path, default_wait_times, wait_time_labels):
        super().__init__(parent)
        self.main_app = main_app
        self.tab_name = tab_name
        self.default_template_path = default_template_path
        self.default_wait_times = default_wait_times
        self.wait_time_labels = wait_time_labels
        self.running = False
        self.wait_times = dict(default_wait_times)
        self._thread = None
        self._build_ui()

    def _build_ui(self):
        raise NotImplementedError("子类必须实现_build_ui方法")

    def _log_status(self, msg):
        def _do():
            self.status_text.config(state="normal")
            ts = datetime.now().strftime('%H:%M:%S')
            self.status_text.insert("end", f"[{ts}] {msg}\n")
            self.status_text.see("end")
            self.status_text.config(state="disabled")
        if threading.current_thread() is threading.main_thread():
            _do()
        else:
            self.main_app.root.after(0, _do)

    def _clear_status(self):
        self.status_text.config(state="normal")
        self.status_text.delete("1.0", "end")
        self.status_text.config(state="disabled")

    def _browse_file(self):
        path = filedialog.askopenfilename(
            title="选择包含关键词的 Excel 文件",
            filetypes=[("Excel 文件", "*.xlsx"), ("所有文件", "*.*")],
            parent=self.main_app.root,
            initialdir=str(TEMPLATES_DIR)
        )
        if path:
            self.file_var.set(path)
            self._log_status(f"已选择: {Path(path).name}")

    def _open_wait_settings(self):
        dlg = WaitTimeSettingsDialog(
            self.main_app.root, 
            self.wait_times, 
            self.wait_time_labels, 
            self.default_wait_times,
            f"{self.tab_name} - 等待时间设置"
        )
        if dlg.result is not None:
            self.wait_times = dlg.result
            total = sum(self.wait_times.values())
            self.wait_label.config(text=f"（已自定义: 共 {len(self.wait_times)} 项，总基准 {total}ms）")
            self._log_status("等待时间已更新")

    def _check_deps(self):
        missing = []
        for mod in ("playwright", "openpyxl", "pandas"):
            try:
                __import__(mod)
            except ImportError:
                missing.append(mod)
        return len(missing) == 0, missing, sys.executable

    def _start_execution(self):
        file_path = self.file_var.get().strip()
        if not file_path:
            messagebox.showwarning("提示", "请先选择 Excel 文件！", parent=self.main_app.root)
            return
        if not Path(file_path).exists():
            messagebox.showerror("错误", "文件不存在！", parent=self.main_app.root)
            return
        if not file_path.lower().endswith(".xlsx"):
            messagebox.showerror("错误", "请选择 .xlsx 格式的 Excel 文件！", parent=self.main_app.root)
            return

        ok, missing, py_path = self._check_deps()
        if not ok:
            messagebox.showerror(
                "缺少必要模块",
                f"以下模块未安装: {', '.join(missing)}\n\n"
                f"当前 Python: {py_path}\n\n"
                f"请执行: {py_path} -m pip install {' '.join(missing)}\n\n"
                f"然后重新启动程序。",
                parent=self.main_app.root
            )
            return

        self.running = True
        self.start_btn.config(state="disabled")
        self.stop_btn.config(state="normal")
        self.progress.start(15)
        self._clear_status()
        self._log_status("开始执行...")

        self._thread = threading.Thread(target=self._run_automation, args=(file_path,), daemon=True)
        self._thread.start()

    def _stop_execution(self):
        self.running = False
        self._on_complete(False, "已手动停止")

    def _on_complete(self, success, msg):
        self.running = False
        self.main_app.root.after(0, self.progress.stop)
        self.main_app.root.after(0, lambda: self.start_btn.config(state="normal"))
        self.main_app.root.after(0, lambda: self.stop_btn.config(state="disabled"))
        self._log_status(msg)
        if success:
            self.main_app.root.after(0, lambda: messagebox.showinfo("完成", f"{msg}\n\n数据已写入 Excel 文件。", parent=self.main_app.root))
        else:
            self.main_app.root.after(0, lambda: messagebox.showwarning("提示", msg, parent=self.main_app.root))

    def _run_automation(self, excel_path):
        raise NotImplementedError("子类必须实现_run_automation方法")


class Tab30DaySearch(BaseTabFrame):
    """选项卡1: 30天搜索指数查询"""

    def __init__(self, parent, main_app):
        super().__init__(
            parent, 
            main_app, 
            "30天搜索指数", 
            EXCEL_30DAY_DEFAULT,
            DEFAULT_WAIT_TIMES_30DAY,
            WAIT_TIME_LABELS_30DAY
        )

    def _build_ui(self):
        tk.Label(
            self, text="30天搜索指数查询 - 悬停漏斗读取筛选表格",
            font=("微软雅黑", 12, "bold"), fg="#2196F3"
        ).pack(pady=(10, 2))

        tk.Label(
            self, text="功能: 自动读取月搜索指数和市场出价数据",
            font=("微软雅黑", 9), fg="gray"
        ).pack(pady=(0, 6))

        file_frame = tk.LabelFrame(self, text="Excel 模板文件", padx=10, pady=8)
        file_frame.pack(fill="x", padx=15, pady=6)

        self.file_var = tk.StringVar()
        self.file_var.set(self.default_template_path)
        file_entry = tk.Entry(file_frame, textvariable=self.file_var, width=55, state="readonly")
        file_entry.pack(side="left", padx=(0, 8))

        tk.Button(
            file_frame, text="选择文件", command=self._browse_file, width=8
        ).pack(side="left")

        wait_frame = tk.Frame(self)
        wait_frame.pack(fill="x", padx=15, pady=(4, 2))

        self.wait_btn = tk.Button(
            wait_frame, text="等待时间设置", command=self._open_wait_settings,
            font=("微软雅黑", 9), fg="#1976D2"
        )
        self.wait_btn.pack(side="left")

        self.wait_label = tk.Label(
            wait_frame, text=f"（当前: 共 {len(self.wait_times)} 项，按默认值配置）",
            font=("微软雅黑", 8), fg="gray"
        )
        self.wait_label.pack(side="left", padx=(8, 0))

        status_frame = tk.LabelFrame(self, text="执行状态", padx=10, pady=8)
        status_frame.pack(fill="both", expand=True, padx=15, pady=6)

        self.status_text = tk.Text(
            status_frame, height=8, width=62, font=("Consolas", 9),
            state="disabled", wrap="word"
        )
        scrollbar = ttk.Scrollbar(status_frame, command=self.status_text.yview)
        self.status_text.configure(yscrollcommand=scrollbar.set)
        self.status_text.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

        self.progress = ttk.Progressbar(status_frame, mode="indeterminate", length=520)
        self.progress.pack(fill="x", pady=(5, 0))

        btn_frame = tk.Frame(self)
        btn_frame.pack(fill="x", padx=15, pady=(10, 10))

        self.start_btn = tk.Button(
            btn_frame, text="开始执行", command=self._start_execution,
            font=("微软雅黑", 11, "bold"), bg="#4CAF50", fg="white",
            width=14, height=1, relief="raised", cursor="hand2"
        )
        self.start_btn.pack(side="left", padx=(0, 10))

        self.stop_btn = tk.Button(
            btn_frame, text="停止", command=self._stop_execution,
            font=("微软雅黑", 11), width=8, state="disabled"
        )
        self.stop_btn.pack(side="left")

    def _run_automation(self, excel_path):
        old_stdout = sys.stdout
        captured = io.StringIO()
        sys.stdout = captured

        try:
            asyncio.run(self._run_async(excel_path))
        except Exception as e:
            print(f"\n执行出错: {e}", flush=True)
            self._on_complete(False, f"执行失败: {str(e)[:200]}")
        finally:
            sys.stdout = old_stdout

    async def _run_async(self, excel_path):
        import openpyxl
        from playwright.async_api import async_playwright

        wt = self.wait_times

        def ms(val):
            return val / 1000.0

        async def safe_sleep(seconds):
            elapsed = 0.0
            while elapsed < seconds:
                if not self.running:
                    raise InterruptedError("用户已停止")
                chunk = min(0.1, seconds - elapsed)
                await asyncio.sleep(chunk)
                elapsed += chunk

        async def cleanup_page(page):
            try:
                await page.evaluate("""() => {
                    const closeBtn = document.querySelector('.d-drawer-close');
                    if (closeBtn) closeBtn.click();
                }""")
                await safe_sleep(0.3)
            except:
                pass

            try:
                await page.keyboard.press("Escape")
                await safe_sleep(ms(wt["escape_key"]))
            except:
                pass

        async def clear_keyword_tags(page):
            try:
                await page.evaluate("""() => {
                    const clearBtn = document.querySelector('.search-keyword-header .d-select-clear');
                    if (clearBtn) clearBtn.click();
                }""")
                await safe_sleep(0.5)
            except:
                pass

        async def input_and_search(page, keyword):
            clear_keyword_tags(page)
            await safe_sleep(ms(wt["clear_input"]))

            try:
                ph = page.locator(".d-select-placeholder").first
                if await ph.count() > 0:
                    await ph.click(force=True, timeout=3000)
            except Exception:
                await page.evaluate("""() => {
                    const ph = document.querySelector('.d-select-placeholder');
                    if (ph) { ph.click(); }
                }""")
            await safe_sleep(ms(wt["input_activate"]))

            inp = page.locator(".d-select-input-filter input").first
            if await inp.count() > 0:
                await inp.click(force=True)
                await safe_sleep(0.1)
                await page.keyboard.press("Control+a")
                await page.keyboard.press("Delete")
                await safe_sleep(ms(wt["clear_input"]))

                for ch in keyword:
                    if not self.running:
                        return False
                    await inp.type(ch, delay=wt["type_char"])
                await safe_sleep(ms(wt["type_done"]))
                await inp.press("Enter")
                await safe_sleep(ms(wt["enter_key"]))
                return True
            return False

        async def hover_funnel_icon(page):
            try:
                pos = await page.evaluate("""() => {
                    const ths = document.querySelectorAll('th');
                    for (const th of ths) {
                        if (th.textContent.trim().includes('推荐理由')) {
                            const svgs = th.querySelectorAll('svg');
                            if (svgs.length > 0) {
                                const svg = svgs[svgs.length - 1];
                                const rect = svg.getBoundingClientRect();
                                return {
                                    x: rect.left + rect.width / 2,
                                    y: rect.top + rect.height / 2,
                                    visible: rect.width > 0 && rect.height > 0
                                };
                            }
                        }
                    }
                    return null;
                }""")

                if pos and pos.get('visible'):
                    x, y = pos['x'], pos['y']
                    await page.mouse.move(x + 50, y)
                    await safe_sleep(0.05)
                    await page.mouse.move(x + 10, y)
                    await safe_sleep(0.05)
                    await page.mouse.move(x, y)
                    await safe_sleep(ms(wt["funnel_hover"]))
                    return True
            except Exception as e:
                self._log_status(f"漏斗定位警告: {str(e)[:50]}")
            return False

        async def read_filter_table_data(page, search_keyword):
            await safe_sleep(ms(wt["table_read"]))
            try:
                result = await page.evaluate("""(kw) => {
                    const allTables = document.querySelectorAll('table.d-new-table');
                    let dataTable = null;
                    for (const t of allTables) {
                        const trs = t.querySelectorAll('tr');
                        const ths = t.querySelectorAll('th');
                        if (ths.length === 0 && trs.length > 1) {
                            dataTable = t;
                            break;
                        }
                    }

                    if (!dataTable) {
                        for (const t of allTables) {
                            if (t.textContent.includes('恩格尔') || t.textContent.includes('月搜索')) {
                                dataTable = t;
                                break;
                            }
                        }
                    }

                    if (!dataTable) return { error: 'data_table_not_found' };

                    const rows = dataTable.querySelectorAll('tr');
                    if (rows.length < 2) return { error: 'not_enough_rows' };

                    const KW_COL = 1;
                    const MONTH_COL = 4;
                    const BID_COL = 5;

                    let found = false;
                    let monthValue = null;
                    let bidValue = null;

                    for (let i = 0; i < rows.length; i++) {
                        const cells = rows[i].querySelectorAll('td');
                        if (cells.length <= KW_COL) continue;
                        const kwText = (cells[KW_COL].textContent || '').trim();
                        if (kwText === kw) {
                            found = true;
                            if (cells.length > MONTH_COL) {
                                const txt = cells[MONTH_COL].textContent.trim().replace(/[,，￥¥元]/g, '');
                                if (txt && !isNaN(txt)) monthValue = parseFloat(txt);
                            }
                            if (cells.length > BID_COL) {
                                const txt = cells[BID_COL].textContent.trim().replace(/[,，￥¥元]/g, '');
                                if (txt && !isNaN(txt)) bidValue = parseFloat(txt);
                            }
                            break;
                        }
                    }
                    return { found, monthIndex: monthValue, marketBid: bidValue };
                }""", search_keyword)
                return result
            except Exception as e:
                return {"error": str(e)}

        async def process_keyword(page, wb, keyword, row_num):
            self._log_status(f"--- 处理关键词: '{keyword}' ---")

            try:
                await page.reload()
                await safe_sleep(ms(wt["page_reload"]))
                await page.keyboard.press("Escape")
                await safe_sleep(ms(wt["escape_key"]))

                cleanup_page(page)

                ok = await input_and_search(page, keyword)
                if not ok:
                    self._log_status("  输入关键词失败")
                    ws = wb.active
                    ws.cell(row=row_num + 1, column=3, value="输入失败")
                    return False

                await hover_funnel_icon(page)

                table_data = await read_filter_table_data(page, keyword)
                if table_data.get("error"):
                    self._log_status(f"  读取失败: {table_data['error']}")
                    ws = wb.active
                    ws.cell(row=row_num + 1, column=3, value="读取失败")
                    return False

                if not table_data.get("found"):
                    self._log_status("  关键词未在表格中匹配")
                    ws = wb.active
                    ws.cell(row=row_num + 1, column=3, value="关键词未匹配")
                    return False

                month_index = table_data.get("monthIndex")
                market_bid = table_data.get("marketBid")
                current_time = datetime.now().strftime('%Y-%m-%d %H:%M')

                self._log_status(f"  月搜索指数: {month_index}")
                self._log_status(f"  市场出价: {market_bid}")

                ws = wb.active
                ws.cell(row=row_num + 1, column=3, value=current_time)
                if month_index:
                    ws.cell(row=row_num + 1, column=4, value=month_index)
                if market_bid:
                    ws.cell(row=row_num + 1, column=5, value=market_bid)

                return True

            except InterruptedError:
                raise
            except Exception as e:
                self._log_status(f"  处理异常: {str(e)[:80]}")
                return False

        self._log_status("读取 Excel 文件...")
        wb = openpyxl.load_workbook(excel_path)
        ws = wb.active
        jobs = []
        for row_idx in range(1, ws.max_row + 1):
            if row_idx == 1:
                continue
            keyword = ws.cell(row=row_idx, column=2).value
            if not keyword or str(keyword).strip() == "":
                continue
            existing = ws.cell(row=row_idx, column=4).value
            if existing:
                continue
            jobs.append((row_idx - 1, str(keyword).strip()))

        self._log_status(f"共 {len(jobs)} 个关键词待处理")

        if len(jobs) == 0:
            self._on_complete(True, "没有需要处理的关键词（D列已有数据的行已跳过）")
            return

        self._log_status("连接浏览器...")
        async with async_playwright() as p:
            browser = await p.chromium.connect_over_cdp(CDP_URL)
            page = browser.contexts[0].pages[0]
            self._log_status(f"已连接页面: {await page.title()}")

            success_count = 0
            fail_count = 0

            for row_idx, kw in jobs:
                if not self.running:
                    self._log_status("用户已停止")
                    break

                self._log_status(f"\n=== [{jobs.index((row_idx, kw)) + 1}/{len(jobs)}] '{kw}' ===")

                try:
                    if await process_keyword(page, wb, kw, row_idx):
                        success_count += 1
                    else:
                        fail_count += 1
                except InterruptedError:
                    self._log_status("用户已停止")
                    break

                wb.save(excel_path)
                self._log_status("  进度已保存")

            wb.close()
            await browser.close()

        self._on_complete(True, f"处理完成！成功 {success_count} 个，失败 {fail_count} 个。")


class TabTrendQuery(BaseTabFrame):
    """选项卡2: 关键词趋势查询"""

    def __init__(self, parent, main_app):
        super().__init__(
            parent, 
            main_app, 
            "关键词趋势查询", 
            EXCEL_TREND_DEFAULT,
            DEFAULT_WAIT_TIMES_TREND,
            WAIT_TIME_LABELS_TREND
        )

    def _build_ui(self):
        tk.Label(
            self, text="关键词趋势查询 - 点击链接设置日期范围",
            font=("微软雅黑", 12, "bold"), fg="#4CAF50"
        ).pack(pady=(10, 2))

        tk.Label(
            self, text="功能: 点击关键词链接，自定义日期范围，读取月搜索指数",
            font=("微软雅黑", 9), fg="gray"
        ).pack(pady=(0, 6))

        file_frame = tk.LabelFrame(self, text="Excel 模板文件", padx=10, pady=8)
        file_frame.pack(fill="x", padx=15, pady=6)

        self.file_var = tk.StringVar()
        self.file_var.set(self.default_template_path)
        file_entry = tk.Entry(file_frame, textvariable=self.file_var, width=55, state="readonly")
        file_entry.pack(side="left", padx=(0, 8))

        tk.Button(
            file_frame, text="选择文件", command=self._browse_file, width=8
        ).pack(side="left")

        wait_frame = tk.Frame(self)
        wait_frame.pack(fill="x", padx=15, pady=(4, 2))

        self.wait_btn = tk.Button(
            wait_frame, text="等待时间设置", command=self._open_wait_settings,
            font=("微软雅黑", 9), fg="#1976D2"
        )
        self.wait_btn.pack(side="left")

        self.wait_label = tk.Label(
            wait_frame, text=f"（当前: 共 {len(self.wait_times)} 项，按默认值配置）",
            font=("微软雅黑", 8), fg="gray"
        )
        self.wait_label.pack(side="left", padx=(8, 0))

        status_frame = tk.LabelFrame(self, text="执行状态", padx=10, pady=8)
        status_frame.pack(fill="both", expand=True, padx=15, pady=6)

        self.status_text = tk.Text(
            status_frame, height=8, width=62, font=("Consolas", 9),
            state="disabled", wrap="word"
        )
        scrollbar = ttk.Scrollbar(status_frame, command=self.status_text.yview)
        self.status_text.configure(yscrollcommand=scrollbar.set)
        self.status_text.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

        self.progress = ttk.Progressbar(status_frame, mode="indeterminate", length=520)
        self.progress.pack(fill="x", pady=(5, 0))

        btn_frame = tk.Frame(self)
        btn_frame.pack(fill="x", padx=15, pady=(10, 10))

        self.start_btn = tk.Button(
            btn_frame, text="开始执行", command=self._start_execution,
            font=("微软雅黑", 11, "bold"), bg="#4CAF50", fg="white",
            width=14, height=1, relief="raised", cursor="hand2"
        )
        self.start_btn.pack(side="left", padx=(0, 10))

        self.stop_btn = tk.Button(
            btn_frame, text="停止", command=self._stop_execution,
            font=("微软雅黑", 11), width=8, state="disabled"
        )
        self.stop_btn.pack(side="left")

    def _run_automation(self, excel_path):
        old_stdout = sys.stdout
        captured = io.StringIO()
        sys.stdout = captured

        try:
            asyncio.run(self._run_async(excel_path))
        except Exception as e:
            print(f"\n执行出错: {e}", flush=True)
            self._on_complete(False, f"执行失败: {str(e)[:200]}")
        finally:
            sys.stdout = old_stdout

    async def _run_async(self, excel_path):
        import pandas as pd
        from openpyxl import load_workbook
        from playwright.async_api import async_playwright

        wt = self.wait_times

        def ms(val):
            return val / 1000.0

        async def safe_sleep(seconds):
            elapsed = 0.0
            while elapsed < seconds:
                if not self.running:
                    raise InterruptedError("用户已停止")
                chunk = min(0.1, seconds - elapsed)
                await asyncio.sleep(chunk)
                elapsed += chunk

        async def process_keyword(page, keyword, date_start, date_end):
            self._log_status(f"--- 处理关键词: '{keyword}' ---")

            try:
                ph = page.locator(".d-select-placeholder").first
                if await ph.count() > 0:
                    await ph.click(force=True, timeout=3000)
            except Exception:
                await page.evaluate("""() => {
                    const ph = document.querySelector('.d-select-placeholder');
                    if (ph) { ph.click(); }
                }""")
            await safe_sleep(ms(wt["input_activate"]))

            inp = page.locator(".d-select-input-filter input").first
            if await inp.count() > 0:
                await inp.click(force=True)
                await safe_sleep(0.1)
                await page.keyboard.press("Control+a")
                await page.keyboard.press("Delete")
                await safe_sleep(ms(wt["clear_input"]))

                for ch in keyword:
                    if not self.running:
                        return None
                    await inp.type(ch, delay=wt["type_char"])
                await safe_sleep(ms(wt["type_done"]))
                await inp.press("Enter")
                self._log_status("  已输入关键词并按 Enter")
                await safe_sleep(ms(wt["enter_key"]))

            await page.mouse.click(500, 550)
            await safe_sleep(ms(wt["close_dropdown_1"]))
            await page.mouse.click(500, 600)
            await safe_sleep(ms(wt["close_dropdown_2"]))

            first_link = page.locator(
                ".word-list-table tbody tr:first-child a, "
                ".word-list-table .d-table__body tr:first-child a"
            ).first
            if await first_link.count() > 0:
                await first_link.scroll_into_view_if_needed()
                await safe_sleep(ms(wt["link_scroll"]))
                txt = await first_link.inner_text()
                self._log_status(f"  点击关键词链接: '{txt}'")
                await first_link.click(force=True)
            else:
                self._log_status("  未找到关键词链接")
                return None
            await safe_sleep(ms(wt["link_click"]))

            ds = date_start.split(" ")[0] if " " in str(date_start) else str(date_start)
            de = date_end.split(" ")[0] if " " in str(date_end) else str(date_end)

            await page.evaluate("""(startDate) => {
                const inp = document.querySelectorAll('.d-daterangepicker-input-filter input')[0];
                if (!inp) return;
                inp.value = startDate;
                inp.dispatchEvent(new Event('input', {bubbles: true, cancelable: true}));
                inp.dispatchEvent(new Event('change', {bubbles: true, cancelable: true}));
            }""", ds)
            await safe_sleep(0.3)

            await page.evaluate("""(endDate) => {
                const inp = document.querySelectorAll('.d-daterangepicker-input-filter input')[1];
                if (!inp) return;
                inp.value = endDate;
                inp.dispatchEvent(new Event('input', {bubbles: true, cancelable: true}));
                inp.dispatchEvent(new Event('change', {bubbles: true, cancelable: true}));
            }""", de)
            await safe_sleep(ms(wt["date_set"]))

            self._log_status(f"  日期已设置: {ds} ~ {de}")
            await safe_sleep(ms(wt["drawer_load"]))

            drawer = page.locator(".d-drawer-content").first
            monthly = None
            if await drawer.count() > 0:
                text = await drawer.inner_text()
                m = re.search(r"月搜索指数[\s\n]*([\d,]+(?:\.\d+)?)", text)
                monthly = m.group(1).replace(",", "") if m else None
                self._log_status(f"  月搜索指数: {monthly}")
            else:
                self._log_status("  未找到数据抽屉")

            await page.keyboard.press("Escape")
            await safe_sleep(ms(wt["popup_close_1"]))
            await page.keyboard.press("Escape")
            await safe_sleep(ms(wt["popup_close_2"]))
            self._log_status("  弹窗已关闭")

            return monthly

        self._log_status("读取 Excel 文件...")
        df = pd.read_excel(excel_path, sheet_name=0, header=None)
        jobs = [
            (i, str(row[1]).strip(), str(row[2]).strip(), str(row[3]).strip())
            for i, row in df.iterrows()
            if i > 0 and pd.notna(row[1]) and str(row[1]).strip() not in ("", "关键词")
        ]
        self._log_status(f"共 {len(jobs)} 个关键词待处理")

        if len(jobs) == 0:
            self._on_complete(True, "没有需要处理的关键词")
            return

        self._log_status("连接浏览器...")
        async with async_playwright() as p:
            browser = await p.chromium.connect_over_cdp(CDP_URL)
            page = browser.contexts[0].pages[0]
            self._log_status(f"已连接页面: {await page.title()}")

            results = {}
            for row_idx, kw, d1, d2 in jobs:
                if not self.running:
                    self._log_status("用户已停止")
                    break

                self._log_status(f"\n=== [{row_idx + 1}/{len(jobs)}] '{kw}' ===")

                try:
                    await page.reload()
                    await safe_sleep(ms(wt["page_reload"]))
                    await page.keyboard.press("Escape")
                    await safe_sleep(ms(wt["escape_key"]))

                    monthly = await process_keyword(page, kw, d1, d2)
                    results[row_idx] = monthly
                except InterruptedError:
                    self._log_status("用户已停止")
                    break

            self._log_status("\n写入结果到 Excel...")
            wb = load_workbook(excel_path)
            ws = wb.active
            for row_idx, monthly in results.items():
                excel_row = row_idx + 1
                if monthly:
                    ws.cell(row=excel_row, column=5, value=int(float(monthly)))
                    self._log_status(f"  E{excel_row} = {monthly}")
                else:
                    ws.cell(row=excel_row, column=5, value="N/A")
                    self._log_status(f"  E{excel_row} = N/A")
            wb.save(excel_path)
            wb.close()

            try:
                expected = pd.read_excel(excel_path, sheet_name=1)
                actual = pd.read_excel(excel_path, sheet_name=0, header=None)
                self._log_status("\n=== 结果对比 ===")
                all_ok = True
                for i in range(len(expected)):
                    kw = expected.iloc[i]["关键词"]
                    exp = int(expected.iloc[i]["月搜索指数"])
                    act_val = actual.iloc[i + 1, 4]
                    act = "N/A" if pd.isna(act_val) or str(act_val) == "N/A" else str(int(float(act_val)))
                    ok = "OK" if str(exp) == act else "MISMATCH"
                    if ok != "OK":
                        all_ok = False
                    self._log_status(f"  '{kw}': 期望={exp} 实际={act} [{ok}]")
                if all_ok:
                    self._log_status("\n全部匹配!")
            except Exception:
                pass

            await browser.close()

        self._on_complete(True, "处理完成！数据已写入 Excel 文件。")


class MainApp:
    """主应用程序"""

    def __init__(self, root):
        self.root = root
        self.root.title("小红书聚光 - 合并版工具")
        self.root.geometry("680x650")
        self.root.resizable(False, False)

        self._build_ui()
        self.root.after(500, self._show_startup_dialog)

    def _build_ui(self):
        tk.Label(
            self.root, text="小红书聚光 - 数据抓取合并工具",
            font=("微软雅黑", 16, "bold")
        ).pack(pady=(12, 2))

        tk.Label(
            self.root, text="两个功能模块独立运行，共享 Edge 浏览器调试连接",
            font=("微软雅黑", 9), fg="gray"
        ).pack(pady=(0, 6))

        tk.Label(
            self.root, text=f"Python: {sys.executable}",
            font=("Consolas", 7), fg="gray"
        ).pack(pady=(0, 4))

        self.notebook = ttk.Notebook(self.root)
        self.notebook.pack(fill="both", expand=True, padx=8, pady=8)

        self.tab1 = Tab30DaySearch(self.notebook, self)
        self.tab2 = TabTrendQuery(self.notebook, self)

        self.notebook.add(self.tab1, text=" 30天搜索指数 ")
        self.notebook.add(self.tab2, text=" 关键词趋势查询 ")

        info_frame = tk.Frame(self.root)
        info_frame.pack(fill="x", padx=15, pady=(0, 10))

        tk.Label(
            info_frame, text="⚠  使用前请确保已在 Edge 浏览器中登录小红书聚光平台并进入关键词规划工具页面",
            font=("微软雅黑", 9), fg="#F44336"
        ).pack()

    def _show_startup_dialog(self):
        msg = (
            "欢迎使用小红书聚光合并版工具！\n\n"
            "点击「确定」后将自动启动 Edge 浏览器调试模式。\n\n"
            "请在浏览器中完成以下操作：\n"
            "1. 打开并登录: https://ad.xiaohongshu.com\n"
            "2. 进入「关键词规划工具」页面\n"
            "3. 回到本程序，在上方选项卡中选择功能开始使用\n\n"
            "两个选项卡功能说明：\n"
            "• 30天搜索指数：悬停漏斗图标读取筛选表格数据\n"
            "• 关键词趋势查询：点击关键词链接设置日期范围\n\n"
            "━━━━━━━━━━━━━━━━━━━━━━━━━━━━━\n"
            "⚠ 内部使用，禁止外传！"
        )
        messagebox.showinfo("启动准备", msg, parent=self.root)
        self._launch_edge_debug()

    def _find_edge(self):
        import shutil
        edge_exe = shutil.which("msedge")
        if edge_exe and Path(edge_exe).exists():
            return edge_exe
        for p in [
            r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
            r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
        ]:
            if Path(p).exists():
                return p
        return None

    def _port_in_use(self, port):
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
            return s.connect_ex(("127.0.0.1", port)) == 0

    def _launch_edge_debug(self):
        if self._port_in_use(CDP_PORT):
            msg = "Edge 调试端口已就绪，可以开始使用"
            self.tab1._log_status(msg)
            self.tab2._log_status(msg)
            return

        edge_exe = self._find_edge()
        if not edge_exe:
            messagebox.showwarning(
                "提示",
                "未找到 Edge 浏览器，请手动打开 Edge 并添加启动参数:\n"
                "--remote-debugging-port=9222",
                parent=self.root
            )
            return

        try:
            subprocess.run(
                ["taskkill", "/F", "/IM", "msedge.exe"],
                stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL
            )
            import time
            time.sleep(2)
        except Exception:
            pass

        try:
            subprocess.Popen([
                edge_exe,
                f"--remote-debugging-port={CDP_PORT}",
                f"--user-data-dir={USER_DATA_DIR}",
                "--no-first-run",
                "--no-default-browser-check",
            ])

            import time
            max_wait = 15
            for i in range(max_wait):
                if self._port_in_use(CDP_PORT):
                    break
                time.sleep(1)
                if i == 0:
                    self.tab1._log_status("正在启动 Edge 浏览器...")

            msg = "Edge 浏览器已启动，请在浏览器中登录聚光平台并进入关键词规划工具"
            self.tab1._log_status(msg)
            self.tab2._log_status(msg)
        except Exception as e:
            messagebox.showerror("错误", f"启动 Edge 失败: {e}", parent=self.root)


def main():
    root = tk.Tk()

    try:
        root.iconbitmap(default=None)
    except:
        pass

    MainApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
