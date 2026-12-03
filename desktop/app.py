# -*- coding: utf-8 -*-
"""DYW 报告批量编制 —— 桌面版

把台账 xlsx 拖进窗口（或点「选择台账」），然后点「一键全流程」即可：
  预检 → 编制上传 → 下载原始记录 → 合并成一个带书签的 PDF

所有输出放在台账同级的「DYW输出_<台账名>」文件夹里。
站点地址 / 账号不写在本文件里：站点从 ~/.workbuddy/dyw_site.txt 或环境变量 DYW_BASE 读取，
账号沿用 ~/.workbuddy/dyw_credentials_*.json。
"""
import os
import sys
import io
import queue
import threading
import importlib
import contextlib
import traceback
import subprocess
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext

HERE = os.path.dirname(os.path.abspath(__file__))
if getattr(sys, "frozen", False):
    SCRIPTS = os.path.join(getattr(sys, "_MEIPASS", HERE), "scripts")
else:
    SCRIPTS = os.path.join(os.path.dirname(HERE), "scripts")
sys.path.insert(0, SCRIPTS)

HOME = os.path.expanduser("~")
WB = os.path.join(HOME, ".workbuddy")
SITE_FILE = os.path.join(WB, "dyw_site.txt")


def read_site():
    if os.path.exists(SITE_FILE):
        try:
            with open(SITE_FILE, encoding="utf-8") as f:
                s = f.read().strip()
            if s:
                return s
        except Exception:
            pass
    return os.getenv("DYW_BASE", "")


def save_site(s):
    os.makedirs(WB, exist_ok=True)
    with open(SITE_FILE, "w", encoding="utf-8") as f:
        f.write(s.strip())


def dec(p):
    """windnd 拖进来的是本地编码 bytes。"""
    if isinstance(p, bytes):
        try:
            return p.decode("utf-8")
        except UnicodeDecodeError:
            return p.decode("gbk", "replace")
    return str(p)


class QueueWriter(io.TextIOBase):
    def __init__(self, q):
        self.q = q

    def write(self, s):
        if s:
            self.q.put(("log", str(s)))
        return len(s)

    def flush(self):
        pass


STEP_LABELS = [
    ("precheck", "① 预检"),
    ("compile", "② 编制上传"),
    ("download", "③ 下载原始记录"),
    ("merge", "④ 合并成册(PDF)"),
]


class App:
    def __init__(self, root):
        self.root = root
        self.q = queue.Queue()
        self.ledger = ""
        self.site = read_site()
        self.running = False
        self.worker = None
        root.title("DYW 报告批量编制")
        root.geometry("960x680")
        root.minsize(820, 560)

        # ---------- 顶部：台账拖放区 ----------
        top = ttk.Frame(root, padding=12)
        top.pack(fill="x")
        ttk.Label(top, text="台账文件", font=("Microsoft YaHei UI", 10, "bold")).pack(anchor="w")

        drop = ttk.LabelFrame(top, padding=14)
        drop.pack(fill="x", pady=(6, 4))
        self.drop_lbl = ttk.Label(
            drop,
            text="把台账 xlsx 拖到这里\n（或点右边「选择台账」）",
            justify="center", foreground="#666",
            font=("Microsoft YaHei UI", 11),
        )
        self.drop_lbl.pack(side="left", fill="x", expand=True)
        ttk.Button(drop, text="选择台账", command=self.pick_ledger).pack(side="right", padx=(12, 0))

        try:
            import windnd
            windnd.hook_dropfiles(root, func=self.on_drop)
        except Exception as e:
            self._log("拖放组件不可用（%s），请用「选择台账」按钮。\n" % e)

        self.path_var = tk.StringVar(value="未选择台账")
        ttk.Label(top, textvariable=self.path_var, foreground="#1a5fb4",
                  font=("Microsoft YaHei UI", 9)).pack(anchor="w", pady=(2, 0))

        # ---------- 站点 ----------
        st = ttk.Frame(top)
        st.pack(fill="x", pady=(8, 0))
        ttk.Label(st, text="站点：").pack(side="left")
        self.site_var = tk.StringVar(value=self.site)
        ttk.Entry(st, textvariable=self.site_var, width=62).pack(side="left", padx=(0, 6))
        ttk.Button(st, text="保存站点", command=self.on_save_site).pack(side="left")

        # ---------- 选项 ----------
        opt = ttk.LabelFrame(root, text="选项", padding=10)
        opt.pack(fill="x", padx=12, pady=(6, 4))
        self.step_vars = {}
        row1 = ttk.Frame(opt); row1.pack(fill="x")
        for key, label in STEP_LABELS:
            v = tk.BooleanVar(value=True)
            self.step_vars[key] = v
            ttk.Checkbutton(row1, text=label, variable=v).pack(side="left", padx=(0, 18))
        row2 = ttk.Frame(opt); row2.pack(fill="x", pady=(8, 0))
        self.force_var = tk.BooleanVar(value=False)
        self.dry_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(row2, text="强制重编（覆盖已上传）", variable=self.force_var).pack(side="left", padx=(0, 18))
        ttk.Checkbutton(row2, text="演练（不上传、不回写）", variable=self.dry_var).pack(side="left", padx=(0, 18))
        ttk.Label(row2, text="只跑前 N 份：").pack(side="left")
        self.limit_var = tk.StringVar(value="")
        ttk.Entry(row2, textvariable=self.limit_var, width=8).pack(side="left")

        # ---------- 按钮 ----------
        btns = ttk.Frame(root, padding=(12, 2))
        btns.pack(fill="x")
        self.btn_all = ttk.Button(btns, text="▶ 一键全流程", command=self.run_all)
        self.btn_all.pack(side="left")
        for key, label in STEP_LABELS:
            ttk.Button(btns, text=label.split(" ", 1)[1],
                       command=lambda k=key: self.run_one(k)).pack(side="left", padx=(6, 0))
        ttk.Button(btns, text="打开输出文件夹", command=self.open_out).pack(side="right")
        ttk.Button(btns, text="清空日志", command=self.clear_log).pack(side="right", padx=(0, 6))

        # ---------- 日志 ----------
        logf = ttk.LabelFrame(root, text="运行日志", padding=4)
        logf.pack(fill="both", expand=True, padx=12, pady=(6, 4))
        self.log = scrolledtext.ScrolledText(logf, wrap="none", height=20,
                                             font=("Consolas", 9))
        self.log.pack(fill="both", expand=True)
        self.status = tk.StringVar(value="就绪")
        ttk.Label(root, textvariable=self.status, foreground="#0a6b3d",
                  padding=(12, 0, 12, 8)).pack(anchor="w")

        self._log("使用说明：① 拖入台账 xlsx → ② 确认站点 → ③ 点「一键全流程」。\n")
        self._log("输出目录：台账同级的 DYW输出_<台账名> 文件夹。\n")
        self.root.after(100, self._pump)

    # ---------------- UI helpers ----------------
    def _log(self, s):
        self.log.insert("end", s)
        self.log.see("end")
        lines = int(self.log.index("end-1c").split(".")[0])
        if lines > 4000:
            self.log.delete("1.0", "2000.0")

    def clear_log(self):
        self.log.delete("1.0", "end")

    def _pump(self):
        try:
            while True:
                kind, payload = self.q.get_nowait()
                if kind == "log":
                    self._log(payload)
                elif kind == "status":
                    self.status.set(payload)
                elif kind == "done":
                    self.running = False
                    self.status.set(payload)
                    for b in self.root.winfo_children():
                        pass
                    self.btn_all.configure(state="normal")
        except queue.Empty:
            pass
        self.root.after(100, self._pump)

    def on_save_site(self):
        s = self.site_var.get().strip().rstrip("/")
        if not s:
            messagebox.showwarning("提示", "站点地址不能为空")
            return
        save_site(s)
        self.site = s
        self._log("站点已保存：%s\n" % s)

    def on_drop(self, paths):
        for p in paths:
            f = dec(p)
            if f.lower().endswith((".xlsx", ".xlsm")):
                self.set_ledger(f)
                break
        else:
            messagebox.showwarning("提示", "请拖入 .xlsx 台账文件")

    def pick_ledger(self):
        f = filedialog.askopenfilename(
            title="选择台账", filetypes=[("Excel 台账", "*.xlsx *.xlsm"), ("所有文件", "*.*")])
        if f:
            self.set_ledger(f)

    def set_ledger(self, f):
        f = os.path.abspath(f)
        self.ledger = f
        self.path_var.set(f)
        stem = os.path.splitext(os.path.basename(f))[0]
        self.workdir = os.path.join(os.path.dirname(f), "DYW输出_" + stem)
        self._log("台账：%s\n输出：%s\n" % (f, self.workdir))

    def open_out(self):
        if not getattr(self, "workdir", ""):
            messagebox.showinfo("提示", "请先选择台账")
            return
        os.makedirs(self.workdir, exist_ok=True)
        try:
            os.startfile(self.workdir)
        except Exception:
            subprocess.Popen(["explorer", self.workdir])

    # ---------------- runner ----------------
    def _guard(self):
        if self.running:
            messagebox.showinfo("提示", "正在运行，请等这一轮结束")
            return False
        if not self.ledger:
            messagebox.showinfo("提示", "请先拖入或选择台账 xlsx")
            return False
        if not os.path.exists(self.ledger):
            messagebox.showerror("错误", "台账文件不存在：%s" % self.ledger)
            return False
        site = self.site_var.get().strip().rstrip("/")
        if site != self.site:
            self.on_save_site()
        return True

    def run_all(self):
        if not self._guard():
            return
        steps = [k for k, _ in STEP_LABELS if self.step_vars[k].get()]
        if not steps:
            messagebox.showinfo("提示", "至少勾选一个步骤")
            return
        self._start(steps)

    def run_one(self, key):
        if not self._guard():
            return
        self._start([key])

    def _start(self, steps):
        self.running = True
        self.btn_all.configure(state="disabled")
        self.status.set("运行中…")
        self.worker = threading.Thread(target=self._work, args=(steps,), daemon=True)
        self.worker.start()

    def _work(self, steps):
        site = self.site_var.get().strip().rstrip("/")
        os.environ["DYW_BASE"] = site
        os.environ["DYW_LEDGER"] = self.ledger
        os.environ["DYW_OUT"] = os.path.join(self.workdir, "docs", "批量执行结果_完整流程.csv")
        os.makedirs(os.path.join(self.workdir, "docs"), exist_ok=True)
        os.makedirs(os.path.join(self.workdir, "outputs"), exist_ok=True)
        os.chdir(self.workdir)
        w = QueueWriter(self.q)
        orig_dir = os.getcwd()
        try:
            with contextlib.redirect_stdout(w), contextlib.redirect_stderr(w):
                for step in steps:
                    self.q.put(("log", "\n" + "=" * 66 + "\n"))
                    self.q.put(("status", "正在执行：%s" % dict(STEP_LABELS)[step]))
                    try:
                        self._exec(step)
                    except SystemExit as e:
                        if e.code not in (0, None):
                            self.q.put(("log", "步骤退出码：%s\n" % e.code))
                    except Exception:
                        self.q.put(("log", "步骤出错：\n" + traceback.format_exc() + "\n"))
        finally:
            os.chdir(orig_dir)
            self.q.put(("done", "完成（可打开输出文件夹查看结果）"))

    def _exec(self, step):
        force = ["--force"] if self.force_var.get() else []
        dry = ["--no-upload"] if self.dry_var.get() else []
        limit = self.limit_var.get().strip()
        lim = ["--limit", limit] if limit.isdigit() and int(limit) > 0 else []

        if step == "precheck":
            self._call("precheck", ["--csv"])
        elif step == "compile":
            self._call("fix_and_run", force + dry + lim)
        elif step == "download":
            self._call("download_records", ["--ledger", self.ledger,
                                            "--out", os.path.join(self.workdir, "outputs")])
        elif step == "merge":
            pdfdir = os.path.join(self.workdir, "outputs")
            outpdf = os.path.join(pdfdir, "原始记录合并册.pdf")
            if not os.path.isdir(pdfdir) or not any(
                    f.lower().endswith(".pdf") for f in os.listdir(pdfdir)):
                self.q.put(("log", "没有找到单份 PDF，请先执行「下载原始记录」。\n"))
                return
            self._call("merge_pdfs", ["--ledger", self.ledger,
                                      "--folder", pdfdir, "--out", outpdf])
            if os.path.exists(outpdf):
                self.q.put(("log", "\n合并册：%s\n" % outpdf))

    def _call(self, name, args):
        # 站点/台账可能在两次运行间改变，模块顶部读取的环境变量需要重新加载
        for m in ("dyw_client", "report_engine", "precheck", "fix_and_run",
                  "download_records", "merge_pdfs"):
            if m in sys.modules:
                importlib.reload(sys.modules[m])
        mod = importlib.import_module(name)
        old_argv = sys.argv[:]
        sys.argv = [os.path.join(SCRIPTS, name + ".py")] + args
        self.q.put(("log", "> %s %s\n" % (name, " ".join(args))))
        try:
            mod.main()
        finally:
            sys.argv = old_argv


def main():
    if "--selftest" in sys.argv:
        out = []
        out.append("frozen=%s" % getattr(sys, "frozen", False))
        out.append("SCRIPTS=" + SCRIPTS)
        out.append("scripts_exist=%s" % os.path.isdir(SCRIPTS))
        for m in ("dyw_client", "report_engine", "precheck", "fix_and_run",
                  "download_records", "merge_pdfs", "windnd", "requests",
                  "openpyxl", "pypdf"):
            try:
                importlib.import_module(m)
                out.append("OK   " + m)
            except Exception as e:
                out.append("FAIL " + m + " " + repr(e))
        p = os.path.join(os.environ.get("TEMP", "."), "dyw_desktop_selftest.txt")
        with open(p, "w", encoding="utf-8") as f:
            f.write("\n".join(out))
        return
    root = tk.Tk()
    try:
        root.iconbitmap(default="")
    except Exception:
        pass
    App(root)
    root.mainloop()


if __name__ == "__main__":
    main()
