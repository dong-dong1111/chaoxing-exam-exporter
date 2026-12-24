# -*- coding: utf-8 -*-
"""
学习通试题导出器（图形界面版）

支持两种页面：
  1) 考试详情页（查看详情）  https://mooc1.chaoxing.com/exam-ans/exam/test/reVersionPaperMarkContentNew?...
  2) 作业详情页             https://mooc1.chaoxing.com/mooc-ans/mooc2/work/view?...

用法：浏览器里打开「考试详情」或「作业详情」→ 复制地址栏整个网址 → 粘到下面 → 点「开始导出」。
"""
import contextlib
import json
import os
import queue
import subprocess
import sys
import threading
import time
from pathlib import Path

# 打包成 exe 后 __file__ 指向临时目录，配置/输出目录应跟随 exe
if getattr(sys, "frozen", False):
    BASE = Path(sys.executable).resolve().parent
else:
    BASE = Path(__file__).resolve().parent
sys.path.insert(0, str(BASE))

CONFIG = BASE / ".exam_config.json"
DEFAULT_OUT = BASE / "导出试题"


def is_paper_url(s):
    low = (s or "").strip().lower()
    if "chaoxing.com" not in low or "http" not in low:
        return False
    return any(k in low for k in (
        "exam-ans", "reversionpaperm", "work/view", "mooc2/work", "exam/test", "exam-ans/exam"))


def _cli_mode():
    """支持命令行/自动化调用：exe "网址" [-o 目录] [--cookie ...]"""
    argv = sys.argv[1:]
    if not argv:
        return False
    return argv[0].startswith("http") or argv[0] in ("-h", "--help")


def _run_cli():
    log_path = BASE / "last_export_log.txt"
    try:
        with open(log_path, "w", encoding="utf-8") as f:
            with contextlib.redirect_stdout(f), contextlib.redirect_stderr(f):
                import chaoxing_paper as cx
                rc = cx.main(sys.argv[1:])
        return rc or 0
    except Exception:
        try:
            (BASE / "exam_crash.log").write_text(__import__("traceback").format_exc(), encoding="utf-8")
        except Exception:
            pass
        return 1


class App:
    def __init__(self, root):
        import tkinter as tk
        from tkinter import scrolledtext, ttk
        self.tk = tk
        self.ttk = ttk
        self.root = root
        root.title("学习通试题导出器（考试详情 / 作业详情）")
        root.geometry("860x680")
        root.minsize(760, 600)

        self.q = queue.Queue()
        self.worker = None
        self.cfg = self.load_cfg()

        pad = {"padx": 10, "pady": 4}
        frm = ttk.Frame(root)
        frm.pack(fill="both", expand=True)

        tip = ("用法：浏览器进入学习通「考试详情（查看详情）」或「作业详情」页面 → 复制地址栏整个网址粘到下面 → "
               "点「开始导出」。两种页面都支持，简答题的图片答案会自动下载并嵌入 Word。")
        ttk.Label(frm, text=tip, foreground="#444", wraplength=800).pack(anchor="w", **pad)

        # ---- 网址 ----
        head = ttk.Frame(frm)
        head.pack(fill="x", **pad)
        ttk.Label(head, text="页面网址：").pack(side="left")
        ttk.Button(head, text="从剪贴板读取", command=self.paste_clip).pack(side="left", padx=6)
        ttk.Button(head, text="清空", command=self.clear_url).pack(side="left")

        self.txt_url = tk.Text(frm, height=3, wrap="char", font=("Consolas", 10))
        self.txt_url.pack(fill="x", **pad)
        self.txt_url.insert("1.0", self.url_from_clipboard())
        self.txt_url.bind("<Control-a>", self._select_all)

        # ---- Cookie ----
        ck = ttk.Frame(frm)
        ck.pack(fill="x", **pad)
        ttk.Label(ck, text="登录 Cookie：").pack(side="left")
        self.var_cookie = tk.StringVar(value=self.cfg.get("cookie", ""))
        self.ent_cookie = ttk.Entry(ck, textvariable=self.var_cookie, show="•")
        self.ent_cookie.pack(side="left", fill="x", expand=True, padx=4)
        self.var_show = tk.BooleanVar(value=False)
        ttk.Checkbutton(ck, text="显示", variable=self.var_show,
                        command=self.toggle_cookie).pack(side="left")
        ttk.Button(ck, text="从浏览器读取", command=self.read_browser).pack(side="left", padx=4)

        ttk.Label(frm, foreground="#666", wraplength=800,
                  text="Cookie 可留空：点「从浏览器读取」自动获取（读取时需临时关闭 Edge/Chrome）；"
                       "也可在浏览器按 F12 复制 Cookie 粘贴，只保存在本机").pack(anchor="w", padx=10)

        # ---- 输出选项 ----
        od = ttk.Frame(frm)
        od.pack(fill="x", **pad)
        ttk.Label(od, text="保存到：").pack(side="left")
        self.var_out = tk.StringVar(value=self.cfg.get("out", str(DEFAULT_OUT)))
        ttk.Entry(od, textvariable=self.var_out).pack(side="left", fill="x", expand=True, padx=4)
        ttk.Button(od, text="浏览…", command=self.choose_dir).pack(side="left")
        ttk.Button(od, text="打开目录", command=self.open_dir).pack(side="left", padx=4)

        opt = ttk.Frame(frm)
        opt.pack(fill="x", **pad)
        self.var_xlsx = tk.BooleanVar(value=self.cfg.get("xlsx", True))
        self.var_docx = tk.BooleanVar(value=self.cfg.get("docx", True))
        ttk.Checkbutton(opt, text="导出 Excel（题库表 .xlsx）", variable=self.var_xlsx).pack(side="left")
        ttk.Checkbutton(opt, text="导出 Word（打印版 .docx）", variable=self.var_docx).pack(side="left", padx=14)
        ttk.Label(opt, text="（两种都勾选即各生成一份）", foreground="#666").pack(side="left")

        # ---- 按钮 ----
        bt = ttk.Frame(frm)
        bt.pack(fill="x", **pad)
        self.btn_start = tk.Button(bt, text="开始导出", bg="#1a73c9", fg="white",
                                   activebackground="#145ca3", activeforeground="white",
                                   font=("Microsoft YaHei", 11, "bold"), height=1, padx=22,
                                   command=self.start)
        self.btn_start.pack(side="left")
        self.var_status = tk.StringVar(value="就绪")
        ttk.Label(bt, textvariable=self.var_status, foreground="#333").pack(side="left", padx=12)

        # ---- 日志 ----
        self.log = scrolledtext.ScrolledText(frm, height=15, wrap="word",
                                             font=("Consolas", 10), state="disabled")
        self.log.pack(fill="both", expand=True, **pad)

        root.protocol("WM_DELETE_WINDOW", self.on_close)
        self.root.after(100, self.poll)

    # ---------- helpers ----------
    def _select_all(self, e):
        e.widget.tag_add("sel", "1.0", "end-1c")
        return "break"

    def load_cfg(self):
        try:
            return json.loads(CONFIG.read_text(encoding="utf-8"))
        except Exception:
            return {}

    def save_cfg(self):
        try:
            self.cfg.update({
                "cookie": self.var_cookie.get().strip(),
                "out": self.var_out.get().strip(),
                "xlsx": bool(self.var_xlsx.get()),
                "docx": bool(self.var_docx.get()),
            })
            CONFIG.write_text(json.dumps(self.cfg, ensure_ascii=False, indent=2), encoding="utf-8")
        except Exception:
            pass

    def url_from_clipboard(self):
        try:
            s = self.root.clipboard_get().strip()
            return s if is_paper_url(s) else ""
        except Exception:
            return ""

    def paste_clip(self):
        try:
            s = self.root.clipboard_get()
        except Exception:
            s = ""
        lines = [ln.strip() for ln in s.splitlines() if is_paper_url(ln)]
        if not lines:
            self.tk.messagebox.showinfo(
                "提示", "剪贴板里没有学习通「考试详情」或「作业详情」页网址。\n"
                        "请先打开对应页面，再复制地址栏的完整网址。")
            return
        self.txt_url.delete("1.0", "end")
        self.txt_url.insert("1.0", "\n".join(lines))

    def clear_url(self):
        self.txt_url.delete("1.0", "end")

    def toggle_cookie(self):
        self.ent_cookie.config(show="" if self.var_show.get() else "•")

    def choose_dir(self):
        from tkinter import filedialog
        d = filedialog.askdirectory(initialdir=self.var_out.get() or str(BASE))
        if d:
            self.var_out.set(d)

    def open_dir(self):
        d = Path(self.var_out.get().strip() or str(DEFAULT_OUT))
        d.mkdir(parents=True, exist_ok=True)
        try:
            os.startfile(str(d))
        except Exception:
            pass

    def append_log(self, s):
        self.log.configure(state="normal")
        self.log.insert("end", s)
        self.log.see("end")
        self.log.configure(state="disabled")

    def poll(self):
        try:
            while True:
                s = self.q.get_nowait()
                self.append_log(s)
                line = s.strip().splitlines()[-1].strip() if s.strip() else ""
                if line and line.startswith("["):
                    self.var_status.set(line[:52])
        except queue.Empty:
            pass
        except Exception:
            pass
        self.root.after(100, self.poll)

    def put(self, s):
        self.q.put(s if s.endswith("\n") else s + "\n")

    # ---------- 浏览器 Cookie ----------
    @staticmethod
    def close_browsers():
        for img in ("msedge.exe", "chrome.exe"):
            try:
                subprocess.run(["taskkill", "/F", "/T", "/IM", img],
                               stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
                               creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
            except Exception:
                pass

    def _set_cookie(self, ck):
        self.root.after(0, lambda: self.var_cookie.set(ck))
        self.root.after(0, lambda: self.append_log("[✔] 已读取浏览器 Cookie，可直接开始导出\n"))
        self.root.after(0, lambda: self.var_status.set("Cookie 已就绪"))

    def read_browser(self):
        self.append_log("\n[i] 正在尝试读取浏览器里的学习通登录态…\n")
        self.var_status.set("读取 Cookie 中…")

        def job():
            import chaoxing_paper as cx
            ck = cx.cookie_from_browser()
            if ck:
                self._set_cookie(ck)
            else:
                self.root.after(0, self._offer_close_browser)

        threading.Thread(target=job, daemon=True).start()

    def _offer_close_browser(self):
        if self.worker and self.worker.is_alive():
            return
        yes = self.tk.messagebox.askyesno(
            "需要关闭浏览器",
            "没读到 Cookie：Edge / Chrome 正在运行，Windows 会把 Cookie 数据库锁住。\n\n"
            "是否自动关闭 Edge / Chrome 后再读取一次？\n"
            "（未提交的网页内容请先保存；重新打开浏览器后标签页通常会自动恢复）")
        if not yes:
            self.append_log("[i] 已取消。也可以手动粘贴 Cookie：浏览器按 F12 → 网络(Network) → "
                            "刷新页面 → 点任一请求 → 复制 Cookie 请求头的值，粘贴到上面输入框。\n")
            return
        self.append_log("[i] 正在关闭 Edge / Chrome …\n")
        self.var_status.set("关闭浏览器中…")

        def job():
            import chaoxing_paper as cx
            self.close_browsers()
            ck = ""
            for _ in range(14):
                time.sleep(0.5)
                ck = cx.cookie_from_browser()
                if ck:
                    break
            if ck:
                self._set_cookie(ck)
            else:
                self.root.after(0, lambda: self.append_log(
                    "[✘] 仍然读取失败，请手动粘贴 Cookie（F12 → 网络 → 复制 Cookie 请求头的值）\n"))
                self.root.after(0, lambda: self.var_status.set("需要手动填 Cookie"))

        threading.Thread(target=job, daemon=True).start()

    # ---------- 任务 ----------
    def start(self):
        if self.worker and self.worker.is_alive():
            self.tk.messagebox.showinfo("提示", "任务还在进行中，请稍等")
            return
        urls = [ln.strip() for ln in self.txt_url.get("1.0", "end").splitlines() if is_paper_url(ln)]
        if not urls:
            self.tk.messagebox.showwarning(
                "提示", "请先粘贴学习通「考试详情」或「作业详情」页面的完整网址\n"
                        "（形如 https://mooc1.chaoxing.com/exam-ans/... 或 .../mooc2/work/view?...）")
            return
        out = self.var_out.get().strip() or str(DEFAULT_OUT)
        cookie = self.var_cookie.get().strip()
        want_xlsx = bool(self.var_xlsx.get())
        want_docx = bool(self.var_docx.get())
        if not (want_xlsx or want_docx):
            self.tk.messagebox.showwarning("提示", "请至少勾选一种导出格式（Excel 或 Word）")
            return
        self.save_cfg()
        self.btn_start.config(state="disabled")
        self.append_log("\n" + "=" * 62 + "\n")
        self.worker = threading.Thread(
            target=self.work, args=(urls, cookie, out, want_xlsx, want_docx), daemon=True)
        self.worker.start()

    def work(self, urls, cookie, out, want_xlsx, want_docx):
        import chaoxing_paper as cx
        try:
            made_all = []
            for i, u in enumerate(urls, 1):
                if len(urls) > 1:
                    self.put(f"\n[{i}/{len(urls)}] 处理：{u[:90]}…")
                info, items, made = cx.run(u, cookie=cookie, out_dir=out,
                                           want_xlsx=want_xlsx, want_docx=want_docx,
                                           log=self.put)
                made_all.extend(made)
            self.root.after(0, lambda: self.var_status.set("完成"))
            if made_all:
                files_txt = "\n".join(str(p) for p in made_all[:8])
                self.root.after(0, lambda: self.tk.messagebox.showinfo(
                    "导出完成", f"共生成 {len(made_all)} 个文件：\n\n{files_txt}\n\n保存目录：{out}"))
        except Exception as e:
            self.put(f"[✘] 出错：{type(e).__name__}: {e}")
            self.root.after(0, lambda: self.var_status.set("失败"))
            self.root.after(0, lambda: self.tk.messagebox.showerror(
                "导出失败", f"{type(e).__name__}: {e}\n\n请确认：\n"
                             "1) 网址是「考试详情」或「作业详情」页面\n"
                             "2) Cookie 有效（可点「从浏览器读取」）\n"
                             "3) 页面里确实有题目"))
        finally:
            self.root.after(0, lambda: self.btn_start.config(state="normal"))

    def on_close(self):
        self.save_cfg()
        self.root.destroy()


def main():
    import tkinter as tk
    from tkinter import messagebox, ttk
    root = tk.Tk()
    try:
        root.tk.call("tk", "scaling", 1.25)
    except Exception:
        pass
    style = ttk.Style()
    try:
        style.theme_use("vista")
    except Exception:
        pass
    App(root)
    root.mainloop()


if __name__ == "__main__":
    if _cli_mode():
        sys.exit(_run_cli())
    try:
        main()
    except Exception:
        import traceback
        try:
            (BASE / "exam_crash.log").write_text(traceback.format_exc(), encoding="utf-8")
            from tkinter import messagebox
            messagebox.showerror("启动失败", "程序启动出错，详情见同目录 exam_crash.log\n\n"
                                 + traceback.format_exc()[-600:])
        except Exception:
            pass
        raise
