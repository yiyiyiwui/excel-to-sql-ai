"""
Excel → 数据库 导入工具（通用）
支持：MySQL / PostgreSQL / SQLite / SQL Server
依赖：pip install pandas openpyxl sqlalchemy pymysql
      可选：psycopg2-binary（PostgreSQL）/ pyodbc（SQL Server）
运行：python excel_to_mysql.py
"""

import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
import threading
import os
import re
import json
import datetime

# ── 检查必备依赖 ─────────────────────────────────────────────
missing = []
try:
    import pandas as pd
except ImportError:
    missing.append("pandas")
try:
    import sqlalchemy
    from sqlalchemy import create_engine, text, inspect
except ImportError:
    missing.append("sqlalchemy")
try:
    import openpyxl
except ImportError:
    missing.append("openpyxl")

# pymysql 是 MySQL 默认驱动；其他驱动按需安装
try:
    import pymysql  # noqa: F401
except ImportError:
    missing.append("pymysql")

if missing:
    import subprocess, sys
    root_check = tk.Tk()
    root_check.withdraw()
    ans = messagebox.askyesno(
        "缺少依赖",
        f"以下库未安装：{', '.join(missing)}\n\n是否自动安装？",
    )
    if ans:
        for pkg in missing:
            subprocess.check_call([sys.executable, "-m", "pip", "install", pkg])
        messagebox.showinfo("完成", "安装完成，请重新运行程序。")
    root_check.destroy()
    sys.exit()

import pandas as pd
import openpyxl
from sqlalchemy import create_engine, text, inspect as sa_inspect


# ═══════════════════════════════════════════════════════════════
#  数据库方言配置
# ═══════════════════════════════════════════════════════════════
DB_TYPES = {
    "MySQL": {
        "default_port": "3306",
        "needs_server":  True,
        "driver_pkg":    "pymysql",
        "driver_import": "pymysql",
        "url":           "mysql+pymysql://{u}:{p}@{h}:{port}/{db}?charset=utf8mb4",
        "quote":         "`",
    },
    "PostgreSQL": {
        "default_port": "5432",
        "needs_server":  True,
        "driver_pkg":    "psycopg2-binary",
        "driver_import": "psycopg2",
        "url":           "postgresql+psycopg2://{u}:{p}@{h}:{port}/{db}",
        "quote":         '"',
    },
    "SQLite": {
        "default_port": "",
        "needs_server":  False,
        "driver_pkg":    None,
        "driver_import": "sqlite3",
        "url":           "sqlite:///{db}",
        "quote":         '"',
    },
    "SQL Server": {
        "default_port": "1433",
        "needs_server":  True,
        "driver_pkg":    "pyodbc",
        "driver_import": "pyodbc",
        "url":           "mssql+pyodbc://{u}:{p}@{h}:{port}/{db}?driver=ODBC+Driver+17+for+SQL+Server",
        "quote":         "[",  # 用 [name] 包裹
    },
}

CONFIG_PATH = os.path.join(
    os.path.expanduser("~"), ".excel_to_db_config.json")


# ═══════════════════════════════════════════════════════════════
#  颜色 / 字体常量
# ═══════════════════════════════════════════════════════════════
C_BG      = "#1e1e2e"
C_PANEL   = "#2a2a3e"
C_BORDER  = "#3a3a5a"
C_ACCENT  = "#7c6fcd"
C_ACCENT2 = "#a78bfa"
C_GREEN   = "#4ade80"
C_RED     = "#f87171"
C_YELLOW  = "#fbbf24"
C_TEXT    = "#e2e8f0"
C_TEXT2   = "#94a3b8"
C_TEXT3   = "#64748b"
C_ROW_ODD = "#252535"
C_ROW_EVN = "#2e2e42"

FONT_MAIN  = ("Segoe UI", 10)
FONT_BOLD  = ("Segoe UI", 10, "bold")
FONT_TITLE = ("Segoe UI", 13, "bold")
FONT_SMALL = ("Segoe UI", 9)
FONT_MONO  = ("Courier New", 9)


# ═══════════════════════════════════════════════════════════════
#  工具函数
# ═══════════════════════════════════════════════════════════════
def clean_name(s: str, max_len: int = 64) -> str:
    s = re.sub(r"[^\w\u4e00-\u9fa5]", "_", s)
    s = s.strip("_")
    return s[:max_len] or "table"


def fmt_size(n: int) -> str:
    for unit in ("B", "KB", "MB", "GB"):
        if n < 1024:
            return f"{n:.1f} {unit}"
        n /= 1024
    return f"{n:.1f} TB"


def now_str() -> str:
    return datetime.datetime.now().strftime("%H:%M:%S")


def quote_ident(name: str, db_type: str) -> str:
    """按数据库方言给标识符加引号，防 SQL 注入和关键字冲突。"""
    safe = name.replace("\x00", "")
    if db_type == "MySQL":
        return f"`{safe.replace('`', '``')}`"
    if db_type == "SQL Server":
        return f"[{safe.replace(']', ']]')}]"
    return f'"{safe.replace(chr(34), chr(34) * 2)}"'   # 默认双引号（PG/SQLite）


def infer_column_types(df: pd.DataFrame, sample: int = 200) -> pd.DataFrame:
    """把 object 列尝试转成数值/日期，避免数据库里所有列都是 text。

    规则：抽样列里 ≥90% 非空值能成功转换才整列转换；否则保持原样。
    """
    if df.empty:
        return df
    for col in df.columns:
        ser = df[col]
        # 仅处理"看起来像字符串"的列：object / string / 未知
        kind = getattr(ser.dtype, "kind", None)
        if kind not in (None, "O", "U", "S"):
            continue
        non_null = ser.dropna()
        if non_null.empty:
            continue

        sample_ser = non_null.head(sample) if len(non_null) > sample else non_null

        # 1) 数值
        num_sample = pd.to_numeric(sample_ser, errors="coerce")
        if num_sample.notna().sum() >= len(sample_ser) * 0.9:
            num_full = pd.to_numeric(ser, errors="coerce")
            non_null_num = num_full.dropna()
            if not non_null_num.empty and (non_null_num % 1 == 0).all() \
                    and non_null_num.between(-2**63, 2**63 - 1).all():
                df[col] = num_full.astype("Int64")
            else:
                df[col] = num_full
            continue

        # 2) 日期 / 时间
        import warnings
        try:
            with warnings.catch_warnings():
                warnings.simplefilter("ignore")
                dt_sample = pd.to_datetime(sample_ser, errors="coerce")
        except (ValueError, TypeError):
            dt_sample = None
        if dt_sample is not None and dt_sample.notna().sum() >= len(sample_ser) * 0.9:
            with warnings.catch_warnings():
                warnings.simplefilter("ignore")
                df[col] = pd.to_datetime(ser, errors="coerce")
            continue

    return df


def sort_key(v):
    """类型安全的排序 key：None < 数值 < 日期 < 字符串。"""
    if v is None or (isinstance(v, str) and v == ""):
        return (0, 0, "")
    if isinstance(v, bool):
        return (1, int(v), "")
    if isinstance(v, (int, float)):
        return (1, v, "")
    if isinstance(v, datetime.datetime):
        return (2, v.timestamp(), "")
    if isinstance(v, datetime.date):
        return (2, datetime.datetime.combine(
            v, datetime.time()).timestamp(), "")
    s = str(v)
    # 看着像数字的字符串也按数值比
    try:
        return (1, float(s), "")
    except (ValueError, TypeError):
        return (3, 0, s.lower())


def rows_to_tsv(columns: list, rows: list) -> str:
    """把行数据序列化成 TSV，方便粘贴到 Excel。"""
    def cell(v):
        if v is None:
            return ""
        s = str(v)
        return s.replace("\t", "    ").replace("\r", "").replace("\n", " ")
    out = ["\t".join(str(c) for c in columns)]
    for r in rows:
        out.append("\t".join(cell(v) for v in r))
    return "\n".join(out)


# ═══════════════════════════════════════════════════════════════
#  AI 集成（OpenAI 兼容协议）
# ═══════════════════════════════════════════════════════════════
import urllib.request
import urllib.error

AI_PROVIDERS = {
    "DeepSeek (推荐)": {
        "url":    "https://api.deepseek.com/v1/chat/completions",
        "model":  "deepseek-chat",
        "signup": "https://platform.deepseek.com/api_keys",
        "note":   "注册即送 ≈ 1000 万 tokens；写 SQL 质量最高",
    },
    "智谱 GLM-4-Flash (完全免费)": {
        "url":    "https://open.bigmodel.cn/api/paas/v4/chat/completions",
        "model":  "glm-4-flash",
        "signup": "https://open.bigmodel.cn/usercenter/proj-mgmt/apikeys",
        "note":   "GLM-4-Flash 完全免费，仅有限速",
    },
    "Moonshot Kimi": {
        "url":    "https://api.moonshot.cn/v1/chat/completions",
        "model":  "moonshot-v1-8k",
        "signup": "https://platform.moonshot.cn/console/api-keys",
        "note":   "新用户送 15 元额度",
    },
    "Ollama (本地，无需 Key)": {
        "url":    "http://localhost:11434/v1/chat/completions",
        "model":  "qwen2.5:7b",
        "signup": "https://ollama.com/download",
        "note":   "先安装 Ollama 并 `ollama pull qwen2.5:7b`",
    },
    "自定义 (OpenAI 兼容)": {
        "url":    "https://api.openai.com/v1/chat/completions",
        "model":  "gpt-4o-mini",
        "signup": "",
        "note":   "任何 OpenAI 兼容端点都行",
    },
}


def call_ai(messages: list, base_url: str, api_key: str,
            model: str, timeout: float = 60.0) -> str:
    """OpenAI 兼容的 chat completions 调用，返回 assistant 文本。"""
    headers = {"Content-Type": "application/json"}
    if api_key:
        headers["Authorization"] = f"Bearer {api_key}"
    body = json.dumps({
        "model":       model,
        "messages":    messages,
        "temperature": 0.0,
        "max_tokens":  2048,
    }).encode("utf-8")
    req = urllib.request.Request(base_url, data=body,
                                  headers=headers, method="POST")
    try:
        with urllib.request.urlopen(req, timeout=timeout) as r:
            data = json.loads(r.read().decode("utf-8"))
    except urllib.error.HTTPError as e:
        try:
            err_body = e.read().decode("utf-8", errors="replace")
        except Exception:
            err_body = ""
        raise RuntimeError(
            f"HTTP {e.code} {e.reason}: {err_body[:300]}") from e
    except urllib.error.URLError as e:
        raise RuntimeError(f"网络错误：{e.reason}") from e

    try:
        return data["choices"][0]["message"]["content"]
    except (KeyError, IndexError):
        raise RuntimeError(f"响应格式异常：{json.dumps(data)[:300]}")


def collect_schema(engine, db_type: str,
                    max_tables: int = 40,
                    max_cols: int = 30) -> str:
    """把当前库的 schema 序列化成给 AI 读的紧凑文本。"""
    insp   = sa_inspect(engine)
    tables = insp.get_table_names()
    out    = [f"# 数据库类型: {db_type}",
              f"# 共 {len(tables)} 张表"]
    for t in tables[:max_tables]:
        try:
            cols = insp.get_columns(t)
        except Exception:
            continue
        col_strs = []
        for c in cols[:max_cols]:
            col_strs.append(f"{c['name']} {c['type']}")
        out.append(f'CREATE TABLE "{t}" ({", ".join(col_strs)});')
    if len(tables) > max_tables:
        out.append(f"# 还有 {len(tables) - max_tables} 张表未列出")
    return "\n".join(out)


def extract_sql_from_text(text: str) -> str:
    """从 AI 回复里抽出 SQL。优先 ```sql ... ```，其次 ``` ... ```。"""
    m = re.search(r"```sql\s*(.*?)\s*```", text,
                  re.DOTALL | re.IGNORECASE)
    if m:
        return m.group(1).strip()
    m = re.search(r"```\s*(.*?)\s*```", text, re.DOTALL)
    if m:
        candidate = m.group(1).strip()
        # 若代码块内不像 SQL，原文返回
        if re.search(r"\b(SELECT|INSERT|UPDATE|DELETE|CREATE|"
                     r"DROP|ALTER|WITH|SHOW|DESC|PRAGMA)\b",
                     candidate, re.IGNORECASE):
            return candidate
    return text.strip()


def load_config() -> dict:
    try:
        with open(CONFIG_PATH, "r", encoding="utf-8") as f:
            return json.load(f)
    except (OSError, json.JSONDecodeError):
        return {}


def save_config(cfg: dict) -> None:
    try:
        with open(CONFIG_PATH, "w", encoding="utf-8") as f:
            json.dump(cfg, f, ensure_ascii=False, indent=2)
    except OSError:
        pass


# ═══════════════════════════════════════════════════════════════
#  弹窗：Sheet 选择（多 Sheet 时弹出）
# ═══════════════════════════════════════════════════════════════
class SheetSelectDialog(tk.Toplevel):
    """
    返回值 self.result：
      None  → 用户关闭/取消
      list  → 选中的 sheet 名列表
    """
    def __init__(self, parent, filename: str, sheets: list[str]):
        super().__init__(parent)
        self.result = None
        self.title("选择要导入的 Sheet")
        self.configure(bg=C_BG)
        self.resizable(True, True)
        self.minsize(420, 360)
        self.grab_set()

        w, h = 480, 460
        px = parent.winfo_rootx() + (parent.winfo_width()  - w) // 2
        py = parent.winfo_rooty() + (parent.winfo_height() - h) // 2
        self.geometry(f"{w}x{h}+{px}+{py}")

        # ── 关键：底部按钮先 pack，确保任何 DPI / 字体下都可见 ──
        btn_frame = tk.Frame(self, bg=C_BG)
        btn_frame.pack(side=tk.BOTTOM, pady=(0, 16))
        tk.Button(btn_frame, text="  ✅ 确认导入  ", font=FONT_BOLD,
                  bg=C_ACCENT, fg="white", relief="flat", cursor="hand2",
                  activebackground="#6d62b5", activeforeground="white",
                  padx=12, pady=6,
                  command=self._confirm).pack(side=tk.LEFT, padx=(0, 8))
        tk.Button(btn_frame, text="  取消  ", font=FONT_MAIN,
                  bg=C_PANEL, fg=C_TEXT2, relief="flat", cursor="hand2",
                  padx=12, pady=6,
                  command=self.destroy).pack(side=tk.LEFT)

        # 全选/全不选按钮（也用 BOTTOM）
        btn_row = tk.Frame(self, bg=C_BG)
        btn_row.pack(side=tk.BOTTOM, fill=tk.X, padx=20, pady=(0, 8))
        tk.Button(btn_row, text="全选", font=FONT_SMALL,
                  bg=C_PANEL, fg=C_TEXT2, relief="flat", cursor="hand2",
                  command=lambda: [v.set(True) for v in self._vars.values()]
                  ).pack(side=tk.LEFT)
        tk.Button(btn_row, text="全不选", font=FONT_SMALL,
                  bg=C_PANEL, fg=C_TEXT2, relief="flat", cursor="hand2",
                  command=lambda: [v.set(False) for v in self._vars.values()]
                  ).pack(side=tk.LEFT, padx=(8, 0))

        # 标题
        tk.Label(self, text="📋 选择要导入的 Sheet 页",
                 font=FONT_BOLD, bg=C_BG, fg=C_TEXT).pack(pady=(16, 4))
        tk.Label(self, text=f"文件：{filename}",
                 font=FONT_SMALL, bg=C_BG, fg=C_TEXT2).pack()
        tk.Label(self, text="（可多选，全不选则跳过该文件）",
                 font=FONT_SMALL, bg=C_BG, fg=C_TEXT3).pack(pady=(0, 10))

        # Sheet 列表（最后 pack，吃剩余空间）
        frame = tk.Frame(self, bg=C_PANEL, bd=0,
                         highlightthickness=1, highlightbackground=C_BORDER)
        frame.pack(fill=tk.BOTH, expand=True, padx=20, pady=(0, 10))

        canvas = tk.Canvas(frame, bg=C_PANEL, bd=0, highlightthickness=0)
        sb = ttk.Scrollbar(frame, orient=tk.VERTICAL, command=canvas.yview)
        canvas.configure(yscrollcommand=sb.set)
        sb.pack(side=tk.RIGHT, fill=tk.Y)
        canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        inner = tk.Frame(canvas, bg=C_PANEL)
        canvas.create_window((0, 0), window=inner, anchor="nw")
        inner.bind("<Configure>",
                   lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        # 鼠标滚轮支持
        canvas.bind_all(
            "<MouseWheel>",
            lambda e: canvas.yview_scroll(int(-e.delta / 120), "units"))

        self._vars = {}
        for i, sheet in enumerate(sheets):
            var = tk.BooleanVar(value=True)
            self._vars[sheet] = var
            bg = C_ROW_ODD if i % 2 == 0 else C_ROW_EVN
            row = tk.Frame(inner, bg=bg)
            row.pack(fill=tk.X)
            tk.Checkbutton(row, text=f"  {sheet}", variable=var,
                           bg=bg, fg=C_TEXT, activebackground=bg,
                           activeforeground=C_TEXT, selectcolor=C_PANEL,
                           font=FONT_MAIN, anchor="w").pack(
                               fill=tk.X, padx=8, pady=5)

        # 回车确认 / Esc 取消
        self.bind("<Return>", lambda e: self._confirm())
        self.bind("<Escape>", lambda e: self.destroy())

        self.wait_window()

    def _confirm(self):
        selected = [s for s, v in self._vars.items() if v.get()]
        self.result = selected
        self.destroy()


# ═══════════════════════════════════════════════════════════════
#  弹窗：表已存在时的处理方式
# ═══════════════════════════════════════════════════════════════
class ConflictDialog(tk.Toplevel):
    """
    返回值 self.result：
      None       → 用户关闭/取消（跳过）
      "replace"  → 覆盖
      "append"   → 追加
      "rename"   → 导入为新表（自动加后缀）
      "skip"     → 跳过不导入
    同时返回 self.apply_all：是否对所有冲突应用相同操作
    """
    def __init__(self, parent, table_name: str, rows_existing):
        super().__init__(parent)
        self.result    = None
        self.apply_all = False
        self.title("表已存在")
        self.configure(bg=C_BG)
        self.resizable(True, True)
        self.minsize(440, 360)
        self.grab_set()

        w, h = 480, 400
        px = parent.winfo_rootx() + (parent.winfo_width()  - w) // 2
        py = parent.winfo_rooty() + (parent.winfo_height() - h) // 2
        self.geometry(f"{w}x{h}+{px}+{py}")

        # ── 底部按钮先 pack，避免被挤出 ──
        btn_frame = tk.Frame(self, bg=C_BG)
        btn_frame.pack(side=tk.BOTTOM, pady=(12, 16))
        tk.Button(btn_frame, text="  ✅ 确认  ", font=FONT_BOLD,
                  bg=C_ACCENT, fg="white", relief="flat", cursor="hand2",
                  activebackground="#6d62b5", activeforeground="white",
                  padx=12, pady=6,
                  command=self._confirm).pack(side=tk.LEFT, padx=(0, 8))
        tk.Button(btn_frame, text="  取消（跳过）  ", font=FONT_MAIN,
                  bg=C_PANEL, fg=C_TEXT2, relief="flat", cursor="hand2",
                  padx=12, pady=6,
                  command=self.destroy).pack(side=tk.LEFT)

        # 应用到所有
        self._apply_all_var = tk.BooleanVar(value=False)
        tk.Checkbutton(self, text="对本次导入的所有冲突表应用相同操作",
                       variable=self._apply_all_var,
                       bg=C_BG, fg=C_TEXT2, activebackground=C_BG,
                       activeforeground=C_TEXT, selectcolor=C_PANEL,
                       font=FONT_SMALL).pack(side=tk.BOTTOM, pady=(0, 4))

        # 标题
        tk.Label(self, text="⚠️  目标表已存在",
                 font=FONT_BOLD, bg=C_BG, fg=C_YELLOW).pack(pady=(18, 4))
        rows_text = (f"{rows_existing:,}" if isinstance(rows_existing, int)
                     else str(rows_existing))
        tk.Label(self, text=f"表名：{table_name}　（当前已有 {rows_text} 行数据）",
                 font=FONT_SMALL, bg=C_BG, fg=C_TEXT2).pack(pady=(0, 14))

        # 选项（中间内容，自然填充）
        self._choice = tk.StringVar(value="replace")
        opts = [
            ("replace", "🗑  覆盖原表",     "删除原表所有数据，写入新数据"),
            ("append",  "➕  追加数据",     "保留原数据，在后面追加新数据"),
            ("rename",  "📄  导入为新表",   "自动在表名后加 _1、_2… 新建表"),
            ("skip",    "⏭  跳过不导入",   "保留原表不做任何修改"),
        ]
        for val, label, tip in opts:
            row = tk.Frame(self, bg=C_BG)
            row.pack(fill=tk.X, padx=28, pady=3)
            tk.Radiobutton(row, text=label, variable=self._choice, value=val,
                           bg=C_BG, fg=C_TEXT, activebackground=C_BG,
                           activeforeground=C_TEXT, selectcolor=C_PANEL,
                           font=FONT_MAIN).pack(side=tk.LEFT)
            tk.Label(row, text=f"  {tip}", font=FONT_SMALL,
                     bg=C_BG, fg=C_TEXT3).pack(side=tk.LEFT)

        self.bind("<Return>", lambda e: self._confirm())
        self.bind("<Escape>", lambda e: self.destroy())

        self.wait_window()

    def _confirm(self):
        self.result    = self._choice.get()
        self.apply_all = self._apply_all_var.get()
        self.destroy()


# ═══════════════════════════════════════════════════════════════
#  弹窗：选择导入模式（追加 / 覆盖）
# ═══════════════════════════════════════════════════════════════
class ImportModeDialog(tk.Toplevel):
    """SQL 面板"导入文件到此表"用的简化版冲突弹窗。"""
    def __init__(self, parent, table_name: str, exists: bool):
        super().__init__(parent)
        self.result = None
        self.title("选择导入模式")
        self.configure(bg=C_BG)
        self.resizable(False, False)
        self.grab_set()

        w, h = 420, 240
        px = parent.winfo_rootx() + (parent.winfo_width()  - w) // 2
        py = parent.winfo_rooty() + (parent.winfo_height() - h) // 2
        self.geometry(f"{w}x{h}+{px}+{py}")

        # 底部按钮先 pack
        btn_fr = tk.Frame(self, bg=C_BG)
        btn_fr.pack(side=tk.BOTTOM, pady=14)
        tk.Button(btn_fr, text="  ✅ 确认  ", font=FONT_BOLD,
                  bg=C_ACCENT, fg="white", relief="flat", cursor="hand2",
                  padx=12, pady=6,
                  command=self._ok).pack(side=tk.LEFT, padx=4)
        tk.Button(btn_fr, text="  取消  ", font=FONT_MAIN,
                  bg=C_PANEL, fg=C_TEXT2, relief="flat", cursor="hand2",
                  padx=12, pady=6,
                  command=self.destroy).pack(side=tk.LEFT, padx=4)

        tk.Label(self, text="📥  导入模式",
                 font=FONT_BOLD, bg=C_BG, fg=C_ACCENT2).pack(pady=(18, 4))
        sub = (f"目标表：{table_name}（已存在）"
               if exists else f"目标表：{table_name}（将新建）")
        tk.Label(self, text=sub, font=FONT_SMALL,
                 bg=C_BG, fg=C_TEXT2).pack(pady=(0, 12))

        self._choice = tk.StringVar(
            value="append" if exists else "replace")
        opts = [("append",  "➕  追加到表",   "保留原数据，追加新行"),
                ("replace", "🗑  覆盖原表",   "删除原数据，写入新数据")]
        for val, lab, tip in opts:
            row = tk.Frame(self, bg=C_BG)
            row.pack(fill=tk.X, padx=28, pady=3)
            tk.Radiobutton(row, text=lab, variable=self._choice, value=val,
                           bg=C_BG, fg=C_TEXT, activebackground=C_BG,
                           activeforeground=C_TEXT, selectcolor=C_PANEL,
                           font=FONT_MAIN).pack(side=tk.LEFT)
            tk.Label(row, text=f"  {tip}", font=FONT_SMALL,
                     bg=C_BG, fg=C_TEXT3).pack(side=tk.LEFT)

        self.bind("<Return>", lambda e: self._ok())
        self.bind("<Escape>", lambda e: self.destroy())
        self.wait_window()

    def _ok(self):
        self.result = self._choice.get()
        self.destroy()


# ═══════════════════════════════════════════════════════════════
#  AI 设置对话框
# ═══════════════════════════════════════════════════════════════
class AISettingsDialog(tk.Toplevel):
    def __init__(self, parent, app: "App"):
        super().__init__(parent)
        self.app = app
        self.title("🤖 AI 设置")
        self.configure(bg=C_BG)
        self.resizable(False, False)
        self.grab_set()

        w, h = 540, 360
        px = parent.winfo_rootx() + (parent.winfo_width()  - w) // 2
        py = parent.winfo_rooty() + (parent.winfo_height() - h) // 2
        self.geometry(f"{w}x{h}+{px}+{py}")

        cfg = load_config()
        ai_cfg = cfg.get("ai", {})

        self.v_provider = tk.StringVar(
            value=ai_cfg.get("provider",
                              "智谱 GLM-4-Flash (完全免费)"))
        self.v_key   = tk.StringVar(value=ai_cfg.get("api_key", ""))
        self.v_model = tk.StringVar(
            value=ai_cfg.get("model",
                              AI_PROVIDERS["智谱 GLM-4-Flash (完全免费)"]
                              ["model"]))
        self.v_url   = tk.StringVar(
            value=ai_cfg.get("base_url",
                              AI_PROVIDERS["智谱 GLM-4-Flash (完全免费)"]
                              ["url"]))

        # 底部按钮
        btn_fr = tk.Frame(self, bg=C_BG)
        btn_fr.pack(side=tk.BOTTOM, pady=12)
        tk.Button(btn_fr, text="  💾 保存  ", font=FONT_BOLD,
                  bg=C_ACCENT, fg="white", relief="flat", cursor="hand2",
                  padx=12, pady=6,
                  command=self._save).pack(side=tk.LEFT, padx=4)
        tk.Button(btn_fr, text="  🔗 测试  ", font=FONT_MAIN,
                  bg=C_PANEL, fg=C_TEXT, relief="flat", cursor="hand2",
                  padx=12, pady=6,
                  command=self._test).pack(side=tk.LEFT, padx=4)
        tk.Button(btn_fr, text="  取消  ", font=FONT_MAIN,
                  bg=C_PANEL, fg=C_TEXT2, relief="flat", cursor="hand2",
                  padx=12, pady=6,
                  command=self.destroy).pack(side=tk.LEFT, padx=4)

        # 标题
        tk.Label(self, text="🤖  AI SQL 助手  设置",
                 font=FONT_BOLD, bg=C_BG, fg=C_ACCENT2).pack(
                     pady=(16, 12))

        # 服务商
        def row(label_text, widget):
            fr = tk.Frame(self, bg=C_BG)
            fr.pack(fill=tk.X, padx=24, pady=4)
            tk.Label(fr, text=label_text, width=10, anchor="w",
                     font=FONT_SMALL, bg=C_BG, fg=C_TEXT2).pack(side=tk.LEFT)
            widget(fr)

        def mk_combo(fr):
            cb = ttk.Combobox(fr, textvariable=self.v_provider,
                               values=list(AI_PROVIDERS.keys()),
                               state="readonly", font=FONT_SMALL)
            cb.pack(side=tk.LEFT, fill=tk.X, expand=True, ipady=2)
            cb.bind("<<ComboboxSelected>>",
                     lambda e: self._on_provider_change())
        row("服务商", mk_combo)

        def mk_key(fr):
            e = tk.Entry(fr, textvariable=self.v_key, show="●",
                         bg=C_PANEL, fg=C_TEXT, insertbackground=C_TEXT,
                         relief="flat", highlightthickness=1,
                         highlightbackground=C_BORDER,
                         highlightcolor=C_ACCENT, font=FONT_MAIN)
            e.pack(side=tk.LEFT, fill=tk.X, expand=True, ipady=4)
        row("API Key", mk_key)

        def mk_model(fr):
            e = tk.Entry(fr, textvariable=self.v_model,
                         bg=C_PANEL, fg=C_TEXT, insertbackground=C_TEXT,
                         relief="flat", highlightthickness=1,
                         highlightbackground=C_BORDER,
                         highlightcolor=C_ACCENT, font=FONT_MAIN)
            e.pack(side=tk.LEFT, fill=tk.X, expand=True, ipady=4)
        row("模型", mk_model)

        def mk_url(fr):
            e = tk.Entry(fr, textvariable=self.v_url,
                         bg=C_PANEL, fg=C_TEXT, insertbackground=C_TEXT,
                         relief="flat", highlightthickness=1,
                         highlightbackground=C_BORDER,
                         highlightcolor=C_ACCENT, font=FONT_MAIN)
            e.pack(side=tk.LEFT, fill=tk.X, expand=True, ipady=4)
        row("接口 URL", mk_url)

        # 提示信息
        tip_fr = tk.Frame(self, bg=C_PANEL)
        tip_fr.pack(fill=tk.X, padx=24, pady=(12, 0))
        self.lbl_note = tk.Label(
            tip_fr, text="", font=FONT_SMALL, bg=C_PANEL,
            fg=C_TEXT2, anchor="w", justify="left",
            wraplength=460, padx=10, pady=8)
        self.lbl_note.pack(fill=tk.X)

        # 申请 Key 的 URL（独立一行，可选中、可一键打开/复制）
        url_fr = tk.Frame(tip_fr, bg=C_PANEL)
        url_fr.pack(fill=tk.X, padx=10, pady=(0, 8))
        tk.Label(url_fr, text="申请 Key:",
                 font=FONT_SMALL, bg=C_PANEL, fg=C_TEXT3).pack(side=tk.LEFT)
        self.v_signup_url = tk.StringVar()
        self.entry_signup = tk.Entry(
            url_fr, textvariable=self.v_signup_url,
            bg="#1a1a2e", fg=C_ACCENT2,
            relief="flat", highlightthickness=1,
            highlightbackground=C_BORDER, font=FONT_MONO,
            readonlybackground="#1a1a2e",
            state="readonly")
        self.entry_signup.pack(side=tk.LEFT, fill=tk.X, expand=True,
                                padx=(6, 4), ipady=2)
        tk.Button(url_fr, text="🌐 打开", font=FONT_SMALL,
                  bg=C_ACCENT, fg="white", relief="flat", cursor="hand2",
                  padx=8, pady=2,
                  command=self._open_signup_url).pack(side=tk.LEFT, padx=2)
        tk.Button(url_fr, text="📋 复制", font=FONT_SMALL,
                  bg=C_PANEL, fg=C_TEXT, relief="flat", cursor="hand2",
                  padx=8, pady=2,
                  command=self._copy_signup_url).pack(side=tk.LEFT, padx=2)

        self.lbl_status = tk.Label(self, text="", font=FONT_SMALL,
                                    bg=C_BG, fg=C_TEXT3)
        self.lbl_status.pack(pady=(8, 0))

        self._on_provider_change(load_only=True)

    def _open_signup_url(self):
        url = self.v_signup_url.get().strip()
        if not url:
            return
        import webbrowser
        try:
            webbrowser.open(url)
            self.lbl_status.configure(
                text=f"已在浏览器打开：{url}", fg=C_GREEN)
        except Exception as e:
            self.lbl_status.configure(text=f"打开失败：{e}", fg=C_RED)

    def _copy_signup_url(self):
        url = self.v_signup_url.get().strip()
        if not url:
            return
        self.app._copy_to_clipboard(url)
        self.lbl_status.configure(text=f"已复制：{url}", fg=C_GREEN)

    def _on_provider_change(self, load_only=False):
        prov = self.v_provider.get()
        cfg  = AI_PROVIDERS.get(prov)
        if not cfg:
            return
        if not load_only:
            self.v_model.set(cfg["model"])
            self.v_url.set(cfg["url"])
        self.lbl_note.configure(text=f"💡 {cfg['note']}")
        self.v_signup_url.set(cfg.get("signup", "") or "(此服务商无注册链接)")

    def _test(self):
        self.lbl_status.configure(text="⏳ 测试中…", fg=C_YELLOW)
        self.update()

        def run():
            try:
                ans = call_ai(
                    [{"role": "user", "content": "回复 OK 即可"}],
                    base_url=self.v_url.get().strip(),
                    api_key=self.v_key.get().strip(),
                    model=self.v_model.get().strip(),
                    timeout=20)
                self.after(0, lambda: self.lbl_status.configure(
                    text=f"✅ 连接成功：{ans[:60]}", fg=C_GREEN))
            except Exception as e:
                err = str(e)[:200]
                self.after(0, lambda: self.lbl_status.configure(
                    text=f"❌ {err}", fg=C_RED))
        threading.Thread(target=run, daemon=True).start()

    def _save(self):
        cfg = load_config()
        cfg["ai"] = {
            "provider": self.v_provider.get().strip(),
            "api_key":  self.v_key.get().strip(),
            "model":    self.v_model.get().strip(),
            "base_url": self.v_url.get().strip(),
        }
        save_config(cfg)
        messagebox.showinfo("保存", "AI 配置已保存。", parent=self)
        self.destroy()


# ═══════════════════════════════════════════════════════════════
#  AI 聊天对话框
# ═══════════════════════════════════════════════════════════════
class AIChatDialog(tk.Toplevel):
    def __init__(self, parent, app: "App"):
        super().__init__(parent)
        self.app = app
        self.title("🤖 AI SQL 助手")
        self.configure(bg=C_BG)
        self.resizable(True, True)
        self.minsize(560, 480)
        self.transient(parent)   # 非模态：可同时操作主窗口

        w, h = 760, 640
        px = parent.winfo_rootx() + 50
        py = parent.winfo_rooty() + 50
        self.geometry(f"{w}x{h}+{px}+{py}")

        # 多轮对话历史
        self._messages: list[dict] = []
        self._last_extracted_sql: str | None = None
        self._busy = False

        # ── 顶部工具条 ──
        top = tk.Frame(self, bg=C_PANEL, height=44)
        top.pack(fill=tk.X)
        top.pack_propagate(False)
        tk.Label(top, text="🤖  AI SQL 助手", font=FONT_BOLD,
                 bg=C_PANEL, fg=C_ACCENT2).pack(side=tk.LEFT, padx=14)
        self.lbl_status = tk.Label(
            top, text="", font=FONT_SMALL, bg=C_PANEL, fg=C_TEXT3)
        self.lbl_status.pack(side=tk.LEFT, padx=10)

        tk.Button(top, text="⚙ 设置", font=FONT_SMALL,
                  bg=C_PANEL, fg=C_TEXT2, relief="flat", cursor="hand2",
                  command=self._open_settings).pack(side=tk.RIGHT, padx=8)
        tk.Button(top, text="🗑 清空对话", font=FONT_SMALL,
                  bg=C_PANEL, fg=C_TEXT2, relief="flat", cursor="hand2",
                  command=self._clear).pack(side=tk.RIGHT)

        # ── 中间：对话区 ──
        chat_fr = tk.Frame(self, bg=C_BG)
        chat_fr.pack(fill=tk.BOTH, expand=True, padx=8, pady=(8, 0))
        # 不用 state="disabled"，否则 Ctrl+C 在禁用状态下不响应；
        # 改用 <Key> 拦截，仅允许 Ctrl+C/A 和导航键
        self.chat = scrolledtext.ScrolledText(
            chat_fr, bg="#0d0d1a", fg=C_TEXT,
            insertbackground=C_TEXT, font=FONT_MAIN,
            relief="flat", bd=0, wrap="word",
            highlightthickness=1, highlightbackground=C_BORDER)
        self.chat.pack(fill=tk.BOTH, expand=True)
        self._make_text_readonly(self.chat)
        self.chat.tag_configure("user_h",
                                 foreground=C_ACCENT2, font=FONT_BOLD)
        self.chat.tag_configure("ai_h",
                                 foreground=C_GREEN,   font=FONT_BOLD)
        self.chat.tag_configure("err_h",
                                 foreground=C_RED,     font=FONT_BOLD)
        self.chat.tag_configure("user", foreground=C_TEXT)
        self.chat.tag_configure("ai",   foreground=C_TEXT)
        self.chat.tag_configure("sql",
                                 background="#1a1a2e",
                                 foreground="#a78bfa",
                                 font=FONT_MONO)
        self.chat.tag_configure("err", foreground=C_RED)
        # 选中色：绿色背景 + 白字，深色主题下清晰可见
        self.chat.configure(selectbackground="#16a34a",
                             selectforeground="white",
                             inactiveselectbackground="#16a34a")
        # 关键：把 sel 标签拉到最高优先级，否则上面 sql/ai/err 等
        # 自定义 tag 会"盖住"选中高亮（tag 创建越晚优先级越高）
        self.chat.tag_configure("sel",
                                 background="#16a34a",
                                 foreground="white")
        self.chat.tag_raise("sel")

        # ── 当前 SQL 操作条（动态显示）──
        self.action_bar = tk.Frame(self, bg=C_PANEL)
        # 默认隐藏，AI 给出 SQL 后再显示
        tk.Label(self.action_bar, text="📌 最新 SQL: ",
                 font=FONT_SMALL, bg=C_PANEL, fg=C_TEXT2).pack(
                     side=tk.LEFT, padx=8, pady=6)
        tk.Button(self.action_bar, text="📋 复制",
                  font=FONT_SMALL, bg=C_PANEL, fg=C_TEXT,
                  relief="flat", cursor="hand2",
                  padx=8, pady=2,
                  command=self._copy_sql).pack(side=tk.LEFT, padx=2)
        tk.Button(self.action_bar, text="✏️ 替换 SQL 编辑器",
                  font=FONT_SMALL, bg=C_PANEL, fg=C_TEXT,
                  relief="flat", cursor="hand2",
                  padx=8, pady=2,
                  command=self._replace_editor).pack(side=tk.LEFT, padx=2)
        tk.Button(self.action_bar, text="▶ 直接执行",
                  font=FONT_SMALL, bg=C_GREEN, fg="white",
                  relief="flat", cursor="hand2",
                  padx=8, pady=2,
                  command=self._run_sql).pack(side=tk.LEFT, padx=2)

        # ── 输入区 ──
        in_fr = tk.Frame(self, bg=C_BG)
        in_fr.pack(fill=tk.X, padx=8, pady=8)
        tk.Label(in_fr, text="问题（Ctrl+Enter 发送）：",
                 font=FONT_SMALL, bg=C_BG, fg=C_TEXT3).pack(anchor="w")
        self.input = scrolledtext.ScrolledText(
            in_fr, height=4, bg=C_PANEL, fg=C_TEXT,
            insertbackground=C_TEXT, font=FONT_MAIN,
            relief="flat", bd=0, wrap="word",
            highlightthickness=1, highlightbackground=C_BORDER)
        self.input.pack(fill=tk.X, pady=(2, 6))
        self.input.bind("<Control-Return>",
                         lambda e: (self._send(), "break"))

        send_fr = tk.Frame(in_fr, bg=C_BG)
        send_fr.pack(fill=tk.X)
        self.btn_send = tk.Button(
            send_fr, text="🔮 发送 (Ctrl+Enter)", font=FONT_BOLD,
            bg=C_ACCENT, fg="white", relief="flat", cursor="hand2",
            padx=14, pady=6, command=self._send)
        self.btn_send.pack(side=tk.LEFT)
        tk.Label(send_fr,
                 text=" 💡 例：「查询销售明细中各客户的订单数和总销售额，"
                      "按销售额倒序」",
                 font=FONT_SMALL, bg=C_BG, fg=C_TEXT3).pack(
                     side=tk.LEFT, padx=10)

        self._update_status()
        self._show_intro()

    def _update_status(self):
        cfg = load_config().get("ai", {})
        provider = cfg.get("provider", "(未配置)")
        has_key  = bool(cfg.get("api_key")) or "Ollama" in provider
        if has_key:
            txt = f"已配置：{provider}"
            self.lbl_status.configure(text=txt, fg=C_GREEN)
        else:
            self.lbl_status.configure(
                text=f"⚠️ {provider} 缺少 API Key（点 ⚙ 设置）", fg=C_YELLOW)

    def _show_intro(self):
        if not self.app.engine:
            intro = ("⚠️ 还没连接数据库。先连上再来问，AI 才知道你有什么表。\n")
        else:
            try:
                schema = collect_schema(self.app.engine,
                                         self.app.engine_db_type)
                ntables = schema.count("CREATE TABLE")
                intro = (f"💬 已检测到 {ntables} 张表的结构（会自动告知 AI）\n"
                         f"用自然语言描述你想要的查询，比如：\n"
                         f"  • 查询每个客户的订单总数和总金额\n"
                         f"  • 找出 1 月销量前 10 的产品\n"
                         f"  • 按月份统计销售额并显示环比增长\n")
            except Exception as e:
                intro = f"⚠️ 读取 schema 失败：{e}\n"
        self._append("system", "提示", intro)

    def _append(self, who: str, header: str, content: str):
        if who == "user":
            self.chat.insert(tk.END, f"\n👤 {header}\n", "user_h")
            self.chat.insert(tk.END, f"{content}\n", "user")
        elif who == "ai":
            self.chat.insert(tk.END, f"\n🤖 {header}\n", "ai_h")
            for chunk, is_sql in self._split_code_blocks(content):
                if is_sql:
                    self.chat.insert(tk.END, chunk + "\n", "sql")
                else:
                    self.chat.insert(tk.END, chunk, "ai")
            self.chat.insert(tk.END, "\n")
        elif who == "err":
            self.chat.insert(tk.END, f"\n❌ {header}\n", "err_h")
            self.chat.insert(tk.END, f"{content}\n", "err")
        else:
            self.chat.insert(tk.END, f"\n{content}\n", "ai")
        self.chat.see(tk.END)

    @staticmethod
    def _split_code_blocks(text: str):
        """生成 (chunk, is_sql_block) 对，用于聊天区高亮。"""
        parts = re.split(r"(```(?:sql)?\s*.*?\s*```)",
                          text, flags=re.DOTALL | re.IGNORECASE)
        for p in parts:
            if not p:
                continue
            m = re.match(r"```(?:sql)?\s*(.*?)\s*```",
                         p, re.DOTALL | re.IGNORECASE)
            if m:
                yield m.group(1), True
            else:
                yield p, False

    def _send(self):
        if self._busy:
            return
        question = self.input.get("1.0", tk.END).strip()
        if not question:
            return
        cfg = load_config().get("ai", {})
        if not cfg.get("provider"):
            messagebox.showwarning("未配置",
                                    "请先点 ⚙ 设置 配置 AI 服务商和 API Key。",
                                    parent=self)
            return
        is_ollama = "Ollama" in cfg.get("provider", "")
        if not is_ollama and not cfg.get("api_key"):
            messagebox.showwarning("缺少 Key",
                                    "请先在 ⚙ 设置 中填入 API Key。",
                                    parent=self)
            return

        self.input.delete("1.0", tk.END)
        self._append("user", "我", question)

        # 第一次发问时把 schema + 系统提示词压栈
        if not self._messages:
            sys_prompt = self._build_system_prompt()
            self._messages.append({"role": "system",
                                    "content": sys_prompt})
        self._messages.append({"role": "user", "content": question})

        self._busy = True
        self.btn_send.configure(state="disabled", text="⏳ 思考中…")
        threading.Thread(target=self._ask_thread,
                          args=(cfg,), daemon=True).start()

    def _build_system_prompt(self) -> str:
        try:
            schema = collect_schema(self.app.engine,
                                     self.app.engine_db_type)
        except Exception:
            schema = "(无 schema)"
        db_type = self.app.engine_db_type
        # 各方言的引号
        if db_type == "MySQL":
            quote_rule = "使用反引号 ` 包裹标识符"
        elif db_type == "SQL Server":
            quote_rule = "使用方括号 [name] 包裹标识符"
        else:
            quote_rule = "使用双引号 \" 包裹标识符"

        return (
            "你是一个资深 SQL 工程师，专门为用户编写 SQL 查询。\n\n"
            f"数据库方言：{db_type}\n"
            f"标识符规则：{quote_rule}（含中文、空格或特殊字符的表/列名必须加引号）\n\n"
            "可用表的结构：\n"
            f"{schema}\n\n"
            "回答规则：\n"
            "1. 必须输出可直接执行的 SQL，用 ```sql ... ``` 包裹\n"
            "2. 只用上面列出的表和列，不要编造\n"
            "3. SELECT 默认加 LIMIT 1000 防止数据过大\n"
            "4. 给出非常简短的中文说明（1~2 句），再给 SQL\n"
            "5. 如果用户提问超出 SQL 范围，简洁告知无法实现"
        )

    def _ask_thread(self, cfg: dict):
        try:
            ans = call_ai(
                self._messages,
                base_url=cfg["base_url"],
                api_key=cfg.get("api_key", ""),
                model=cfg["model"],
                timeout=90)
            self._messages.append({"role": "assistant",
                                    "content": ans})
            self.after(0, lambda: self._on_ai_response(ans))
        except Exception as e:
            err = str(e)
            # 失败的问句不留在历史里
            if self._messages and \
                    self._messages[-1]["role"] == "user":
                self._messages.pop()
            self.after(0, lambda: self._on_ai_error(err))

    def _on_ai_response(self, ans: str):
        self._append("ai", "AI", ans)
        sql = extract_sql_from_text(ans)
        if sql and re.search(r"\b(SELECT|INSERT|UPDATE|DELETE|"
                              r"CREATE|DROP|ALTER|WITH)\b",
                              sql, re.IGNORECASE):
            self._last_extracted_sql = sql
            self.action_bar.pack(fill=tk.X, before=self.input.master,
                                  padx=8, pady=(0, 4))
        else:
            self._last_extracted_sql = None
            self.action_bar.pack_forget()
        self._busy = False
        self.btn_send.configure(state="normal",
                                  text="🔮 发送 (Ctrl+Enter)")

    def _on_ai_error(self, err: str):
        self._append("err", "错误", err[:500])
        self._busy = False
        self.btn_send.configure(state="normal",
                                  text="🔮 发送 (Ctrl+Enter)")

    # ── 操作条 ───────────────────────────────────────────────────
    def _copy_sql(self):
        if not self._last_extracted_sql:
            return
        self.app._copy_to_clipboard(self._last_extracted_sql)
        self.lbl_status.configure(text="✅ 已复制 SQL", fg=C_GREEN)

    def _replace_editor(self):
        if not self._last_extracted_sql:
            return
        self.app.sql_editor.delete("1.0", tk.END)
        self.app.sql_editor.insert("1.0", self._last_extracted_sql)
        self.app._highlight_sql()
        self.app.notebook.select(self.app._tab_sql)
        self.lbl_status.configure(
            text="✅ 已写入 SQL 编辑器", fg=C_GREEN)

    def _run_sql(self):
        if not self._last_extracted_sql:
            return
        self.app.sql_editor.delete("1.0", tk.END)
        self.app.sql_editor.insert("1.0", self._last_extracted_sql)
        self.app._highlight_sql()
        self.app.notebook.select(self.app._tab_sql)
        self.app._sql_execute()

    def _open_settings(self):
        AISettingsDialog(self, self.app).wait_window()
        self._update_status()

    def _clear(self):
        self._messages.clear()
        self._last_extracted_sql = None
        self.action_bar.pack_forget()
        self.chat.delete("1.0", tk.END)
        self._show_intro()

    @staticmethod
    def _make_text_readonly(text_widget):
        """让 Text 选中和复制能用，但拦截字符输入。"""
        ALLOW = {
            "Left", "Right", "Up", "Down",
            "Home", "End", "Prior", "Next",
            "Tab", "Escape",
            "Shift_L", "Shift_R",
            "Control_L", "Control_R",
            "Alt_L", "Alt_R",
        }
        ALLOW_CTRL = {"c", "C", "a", "A", "Insert"}

        def on_key(e):
            ctrl = bool(e.state & 0x4)
            if ctrl and e.keysym in ALLOW_CTRL:
                return None      # 放行 Ctrl+C / Ctrl+A
            if e.keysym in ALLOW:
                return None
            return "break"       # 屏蔽其它输入

        text_widget.bind("<Key>", on_key)
        # 屏蔽中键粘贴
        text_widget.bind("<Button-2>", lambda e: "break")
        # 屏蔽拖拽插入
        text_widget.bind("<<PasteSelection>>", lambda e: "break")


# ═══════════════════════════════════════════════════════════════
#  Tab 内嵌：表数据查看器（搜索 / 排序 / 复制）
# ═══════════════════════════════════════════════════════════════
class TableViewerTab(ttk.Frame):
    """一个标签页，展示一张表/查询的全部数据，支持：
       - 列点击排序（升 / 降切换，箭头标识）
       - 顶部搜索框：模糊匹配 + 行高亮 + "X / Y 条"计数
       - Ctrl+C 复制选中行（TSV 格式，能直接粘到 Excel）
       - 刷新 / 关闭按钮
    """
    LIMIT_DEFAULT = 5000

    def __init__(self, notebook: ttk.Notebook, app: "App",
                 table_name: str, sql: str | None = None):
        super().__init__(notebook)
        self.app          = app
        self.table_name   = table_name
        self.sql          = sql or (
            f'SELECT * FROM '
            f'{quote_ident(table_name, app.engine_db_type)} '
            f'LIMIT {self.LIMIT_DEFAULT}')
        self._all_columns: list[str] = []
        self._all_rows:   list[tuple] = []
        self._filtered:   list[tuple] = []
        self._sort_col_idx: int | None = None
        self._sort_desc:    bool = False
        self._loading = False
        self._build_ui()
        self.refresh()

    def _build_ui(self):
        # 必须先初始化，trace 回调可能在 _set_placeholder() 之前先触发
        self._placeholder_active: bool = True
        self._filter_after_id: str | None = None

        # ── 顶部：搜索栏 + 操作按钮 ──
        top = tk.Frame(self, bg=C_BG)
        top.pack(fill=tk.X, padx=6, pady=(6, 4))

        tk.Label(top, text="🔍", font=FONT_MAIN,
                 bg=C_BG, fg=C_TEXT2).pack(side=tk.LEFT, padx=(0, 4))
        self.v_search = tk.StringVar()
        self.v_search.trace_add("write",
                                lambda *a: self._schedule_filter())
        self.entry_search = tk.Entry(
            top, textvariable=self.v_search,
            bg=C_PANEL, fg=C_TEXT, insertbackground=C_TEXT,
            relief="flat", highlightthickness=1,
            highlightbackground=C_BORDER, highlightcolor=C_ACCENT,
            font=FONT_MAIN)
        self.entry_search.pack(side=tk.LEFT, fill=tk.X, expand=True, ipady=4)
        # 占位文字（无原生 placeholder，简易版）
        self._set_placeholder()

        self.lbl_count = tk.Label(top, text="", font=FONT_SMALL,
                                   bg=C_BG, fg=C_TEXT2, width=18, anchor="e")
        self.lbl_count.pack(side=tk.LEFT, padx=(8, 4))

        ttk.Button(top, text="🔄 刷新", style="Ghost.TButton",
                   command=self.refresh).pack(side=tk.LEFT, padx=(4, 0))
        ttk.Button(top, text="📤 导出", style="Ghost.TButton",
                   command=self._export_excel).pack(side=tk.LEFT, padx=(4, 0))
        ttk.Button(top, text="❌ 关闭", style="Ghost.TButton",
                   command=self.close).pack(side=tk.LEFT, padx=(4, 0))

        # ── 中间：Treeview ──
        mid = tk.Frame(self, bg=C_BG)
        mid.pack(fill=tk.BOTH, expand=True, padx=6)
        self.tree = ttk.Treeview(mid, show="headings",
                                  selectmode="extended")
        ysb = ttk.Scrollbar(mid, orient=tk.VERTICAL,
                            command=self.tree.yview)
        xsb = ttk.Scrollbar(mid, orient=tk.HORIZONTAL,
                            command=self.tree.xview)
        self.tree.configure(yscrollcommand=ysb.set,
                             xscrollcommand=xsb.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        ysb.grid(row=0, column=1, sticky="ns")
        xsb.grid(row=1, column=0, sticky="ew")
        mid.rowconfigure(0, weight=1)
        mid.columnconfigure(0, weight=1)

        self.tree.tag_configure("odd",  background=C_ROW_ODD)
        self.tree.tag_configure("evn",  background=C_ROW_EVN)
        # 高亮匹配行：暖色背景 + 黄字
        self.tree.tag_configure("hit",  background="#5b3a1a",
                                          foreground="#fde047")

        # 单击 → 派发：箭头区域排序 / 单元格复制
        self.tree.bind("<Button-1>", self._on_tree_click)
        # Ctrl+C 复制选中行 (TSV) / 右键菜单 / 双击查看完整内容
        for seq in ("<Control-c>", "<Control-C>"):
            self.tree.bind(seq, self._copy_selection)
        self.tree.bind("<Button-3>", self._show_row_menu)
        self.tree.bind("<Double-1>", self._show_cell_dialog)

        # ── 底部状态栏 ──
        self.lbl_status = tk.Label(self, text="加载中…", anchor="w",
                                    font=FONT_SMALL,
                                    bg=C_BG, fg=C_TEXT2)
        self.lbl_status.pack(fill=tk.X, side=tk.BOTTOM, padx=8, pady=(0, 4))

    def _set_placeholder(self):
        self.entry_search.configure(fg=C_TEXT3)
        self.entry_search.insert(0, "搜索表中任意字段（模糊匹配）…")
        self._placeholder_active = True
        self.entry_search.bind("<FocusIn>", self._on_search_focus_in)
        self.entry_search.bind("<FocusOut>", self._on_search_focus_out)

    def _on_search_focus_in(self, e):
        if self._placeholder_active:
            self.entry_search.delete(0, tk.END)
            self.entry_search.configure(fg=C_TEXT)
            self._placeholder_active = False

    def _on_search_focus_out(self, e):
        if not self.entry_search.get():
            self._set_placeholder()

    # ── 加载 ─────────────────────────────────────────────────────
    def refresh(self):
        if self._loading:
            return
        self._loading = True
        self.lbl_status.configure(
            text="⏳ 加载中…", fg=C_YELLOW)
        threading.Thread(target=self._load_thread, daemon=True).start()

    def _load_thread(self):
        import time
        t0 = time.perf_counter()
        try:
            with self.app.engine.connect() as conn:
                res = conn.execute(text(self.sql))
                cols = list(res.keys())
                rows = [tuple(r) for r in res.fetchall()]
            elapsed = (time.perf_counter() - t0) * 1000
            self.after(0, lambda: self._on_loaded(cols, rows, elapsed))
        except Exception as e:
            err = str(e).split("\n")[0][:300]
            self.after(0, lambda: self._on_load_error(err))
        finally:
            self._loading = False

    def _on_loaded(self, cols: list, rows: list, elapsed_ms: float):
        self._all_columns = cols
        self._all_rows    = rows
        self._sort_col_idx = None
        self._sort_desc    = False
        self._build_columns()
        self._apply_filter_and_render()
        self.lbl_status.configure(
            text=(f"✅ 共 {len(rows):,} 行 × {len(cols)} 列"
                  f"  耗时 {elapsed_ms:.0f} ms"
                  "  ｜ 点列名=复制字段名 · 点 ⇅=排序 · 点单元格=复制此值"
                  " · 右键列头=更多 · 双击=查看完整内容"),
            fg=C_GREEN)

    def _on_load_error(self, err: str):
        self.lbl_status.configure(
            text=f"❌ 加载失败：{err}", fg=C_RED)

    # ── 列头 ─────────────────────────────────────────────────────
    def _build_columns(self):
        for it in self.tree.get_children():
            self.tree.delete(it)
        self.tree["columns"] = tuple(
            f"c{i}" for i in range(len(self._all_columns)))
        for i, name in enumerate(self._all_columns):
            cid = f"c{i}"
            # 不再绑 command —— 点列名不会排序，只有点右侧的 ⇅ 箭头才排序
            self.tree.heading(cid, text=f"{name}  ⇅")
            sample = self._all_rows[:50]
            max_chars = max(
                [len(str(name)) + 4] +   # +4 给箭头预留空间
                [len(str(r[i])) if r[i] is not None else 0
                 for r in sample])
            width = min(400, max(90, max_chars * 9))
            self.tree.column(cid, width=width, minwidth=70,
                             anchor="w", stretch=False)

    def _update_heading_arrow(self):
        for i, name in enumerate(self._all_columns):
            if self._sort_col_idx == i:
                arrow = "↓" if self._sort_desc else "↑"
            else:
                arrow = "⇅"
            self.tree.heading(f"c{i}", text=f"{name}  {arrow}")

    # ── 点击派发 ─────────────────────────────────────────────────
    def _on_tree_click(self, event):
        region = self.tree.identify_region(event.x, event.y)
        if region == "heading":
            col_id = self.tree.identify_column(event.x)
            if not col_id or col_id == "#0":
                return None
            try:
                idx = int(col_id.lstrip("#")) - 1
            except ValueError:
                return None
            if idx < 0 or idx >= len(self._all_columns):
                return None
            right = self._col_right_x(idx, col_id)
            in_arrow = (right is not None
                        and right - 30 <= event.x <= right - 2)
            if in_arrow:
                self._sort_by(idx)
            else:
                # 点列名文字 → 复制字段名
                self._copy_column_name(idx)
            return "break"
        if region == "cell":
            self._copy_clicked_cell(event)
            # 不返回 break，让 Treeview 默认选中行
        return None

    def _copy_column_name(self, idx: int):
        if not (0 <= idx < len(self._all_columns)):
            return
        name = str(self._all_columns[idx])
        self.app._copy_to_clipboard(name)
        self.lbl_status.configure(
            text=f"✅ 已复制字段名：{name}", fg=C_GREEN)

    def _copy_column_values(self, idx: int):
        """复制该列所有值（基于当前已过滤的行）。"""
        if not (0 <= idx < len(self._all_columns)):
            return
        vals = []
        for r in self._filtered:
            v = r[idx]
            vals.append("" if v is None else str(v))
        self.app._copy_to_clipboard("\n".join(vals))
        self.lbl_status.configure(
            text=(f"✅ 已复制 [{self._all_columns[idx]}] "
                  f"列共 {len(vals)} 个值"),
            fg=C_GREEN)

    def _col_right_x(self, idx: int, col_id: str):
        """返回该列在可视区中的右边缘 x。"""
        items = self.tree.get_children()
        if items:
            bb = self.tree.bbox(items[0], col_id)
            if bb:
                return bb[0] + bb[2]
        # 无可见行时的回退：按累计宽度估算（不考虑 h-scroll）
        cols = list(self.tree["columns"])
        x = 0
        for i, c in enumerate(cols):
            x += self.tree.column(c, "width")
            if i == idx:
                return x
        return None

    def _arrow_zone_col_idx(self, event):
        col_id = self.tree.identify_column(event.x)
        if not col_id or col_id == "#0":
            return None
        try:
            idx = int(col_id.lstrip("#")) - 1
        except ValueError:
            return None
        if idx < 0 or idx >= len(self._all_columns):
            return None
        right = self._col_right_x(idx, col_id)
        if right is None:
            return None
        # 箭头区：列右边缘前 28px 内
        return idx if right - 30 <= event.x <= right - 2 else None

    def _copy_clicked_cell(self, event):
        row_id = self.tree.identify_row(event.y)
        col_id = self.tree.identify_column(event.x)
        if not row_id or not col_id or col_id == "#0":
            return
        try:
            r = int(row_id)
            c = int(col_id.lstrip("#")) - 1
        except ValueError:
            return
        if c < 0 or r < 0 or r >= len(self._filtered):
            return
        if c >= len(self._all_columns):
            return
        value = self._filtered[r][c]
        col_name = self._all_columns[c]
        text_value = "" if value is None else str(value)
        self.app._copy_to_clipboard(text_value)
        preview = text_value[:60] + ("…" if len(text_value) > 60 else "")
        if not preview:
            preview = "(空)"
        self.lbl_status.configure(
            text=f"✅ 已复制 [{col_name}] = {preview}", fg=C_GREEN)

    # ── 排序 ─────────────────────────────────────────────────────
    def _sort_by(self, col_idx: int):
        if self._sort_col_idx == col_idx:
            self._sort_desc = not self._sort_desc
        else:
            self._sort_col_idx = col_idx
            self._sort_desc = False
        self._all_rows.sort(
            key=lambda r: sort_key(r[col_idx]),
            reverse=self._sort_desc)
        self._update_heading_arrow()
        self._apply_filter_and_render()

    # ── 搜索（带 200ms 防抖）────────────────────────────────────
    def _schedule_filter(self):
        if self._placeholder_active:
            return
        if self._filter_after_id:
            self.after_cancel(self._filter_after_id)
        self._filter_after_id = self.after(
            200, self._apply_filter_and_render)

    def _apply_filter_and_render(self):
        q = ""
        if not self._placeholder_active:
            q = self.v_search.get().strip().lower()
        if q:
            hit = []
            for r in self._all_rows:
                if any(q in str(v).lower()
                       for v in r if v is not None):
                    hit.append(r)
            self._filtered = hit
        else:
            self._filtered = self._all_rows
        self._render(highlight=bool(q))
        if q:
            self.lbl_count.configure(
                text=f"匹配 {len(self._filtered):,}/{len(self._all_rows):,}")
        else:
            self.lbl_count.configure(text="")

    def _render(self, highlight: bool):
        for it in self.tree.get_children():
            self.tree.delete(it)
        # 大数据时分批插入避免冻结
        rows = self._filtered
        max_render = 20000  # 显示上限，搜过滤后通常不会超
        if len(rows) > max_render:
            rows = rows[:max_render]
        for i, r in enumerate(rows):
            vals = tuple("" if v is None else str(v) for v in r)
            tag = "hit" if highlight else (
                "odd" if i % 2 == 0 else "evn")
            self.tree.insert("", tk.END, values=vals,
                             tags=(tag,), iid=str(i))

    # ── 复制 ─────────────────────────────────────────────────────
    def _copy_selection(self, event=None):
        sel = self.tree.selection()
        if not sel:
            self.lbl_status.configure(
                text=("ℹ️ 请先选中行（Ctrl/Shift+点击多选） · "
                      "或单击单元格直接复制单值 · "
                      "或单击列名复制字段名"),
                fg=C_YELLOW)
            return "break"
        rows = []
        for iid in sel:
            try:
                idx = int(iid)
                if 0 <= idx < len(self._filtered):
                    rows.append(self._filtered[idx])
            except (ValueError, IndexError):
                pass
        if not rows:
            return "break"
        self.app._copy_to_clipboard(
            rows_to_tsv(self._all_columns, rows))
        self.lbl_status.configure(
            text=f"✅ 已复制 {len(rows)} 行（含表头，TSV 格式可粘到 Excel）",
            fg=C_GREEN)
        return "break"

    def _show_heading_menu(self, event):
        col_id = self.tree.identify_column(event.x)
        if not col_id or col_id == "#0":
            return
        try:
            idx = int(col_id.lstrip("#")) - 1
        except ValueError:
            return
        if not (0 <= idx < len(self._all_columns)):
            return
        col_name = self._all_columns[idx]
        menu = tk.Menu(self, tearoff=0,
                       bg=C_PANEL, fg=C_TEXT,
                       activebackground=C_ACCENT, activeforeground="white")
        menu.add_command(label=f"📋  复制字段名：{col_name}",
                         command=lambda: self._copy_column_name(idx))
        menu.add_command(
            label=f"📋  复制本列所有值（{len(self._filtered):,} 行）",
            command=lambda: self._copy_column_values(idx))
        menu.add_separator()
        menu.add_command(label="⬆  升序",
                         command=lambda: self._set_sort(idx, False))
        menu.add_command(label="⬇  降序",
                         command=lambda: self._set_sort(idx, True))
        if self._sort_col_idx is not None:
            menu.add_command(label="✕  取消排序",
                             command=self._clear_sort)
        try:
            menu.tk_popup(event.x_root, event.y_root)
        finally:
            menu.grab_release()

    def _set_sort(self, idx: int, desc: bool):
        self._sort_col_idx = idx
        self._sort_desc    = desc
        self._all_rows.sort(
            key=lambda r: sort_key(r[idx]),
            reverse=desc)
        self._update_heading_arrow()
        self._apply_filter_and_render()

    def _clear_sort(self):
        self._sort_col_idx = None
        self._sort_desc    = False
        self._update_heading_arrow()

    def _show_row_menu(self, event):
        # 列头右键 → 列级菜单
        region = self.tree.identify_region(event.x, event.y)
        if region == "heading":
            self._show_heading_menu(event)
            return

        row = self.tree.identify_row(event.y)
        if row and row not in self.tree.selection():
            self.tree.selection_set(row)
        if not self.tree.selection():
            return
        menu = tk.Menu(self, tearoff=0,
                       bg=C_PANEL, fg=C_TEXT,
                       activebackground=C_ACCENT, activeforeground="white")
        menu.add_command(label="📋  复制选中行 (Ctrl+C)",
                         command=lambda: self._copy_selection())

        # 复制单列
        def make_copy_col(idx):
            def _do():
                vals = []
                for iid in self.tree.selection():
                    try:
                        i = int(iid)
                        if 0 <= i < len(self._filtered):
                            v = self._filtered[i][idx]
                            vals.append("" if v is None else str(v))
                    except (ValueError, IndexError):
                        pass
                if vals:
                    self.app._copy_to_clipboard("\n".join(vals))
                    self.lbl_status.configure(
                        text=f"✅ 已复制 {len(vals)} 个值（{self._all_columns[idx]} 列）",
                        fg=C_GREEN)
            return _do

        if self._all_columns:
            sub = tk.Menu(menu, tearoff=0, bg=C_PANEL, fg=C_TEXT,
                          activebackground=C_ACCENT,
                          activeforeground="white")
            for i, c in enumerate(self._all_columns):
                sub.add_command(label=str(c), command=make_copy_col(i))
            menu.add_cascade(label="📋  复制单列…", menu=sub)
        try:
            menu.tk_popup(event.x_root, event.y_root)
        finally:
            menu.grab_release()

    def _show_cell_dialog(self, event):
        """双击行 → 弹窗显示完整内容（长字段查看用）。"""
        row_id = self.tree.identify_row(event.y)
        col_id = self.tree.identify_column(event.x)
        if not row_id or not col_id:
            return
        try:
            r_idx = int(row_id)
            c_idx = int(col_id.lstrip("#")) - 1
            if c_idx < 0:
                return
            value = self._filtered[r_idx][c_idx]
        except (ValueError, IndexError):
            return
        col_name = self._all_columns[c_idx] \
            if 0 <= c_idx < len(self._all_columns) else ""

        win = tk.Toplevel(self)
        win.title(f"单元格：{col_name}")
        win.configure(bg=C_BG)
        win.geometry("520x320")
        win.minsize(360, 200)
        win.grab_set()

        btns = tk.Frame(win, bg=C_BG)
        btns.pack(side=tk.BOTTOM, pady=8)
        tk.Button(btns, text="📋 复制内容", font=FONT_MAIN,
                  bg=C_ACCENT, fg="white", relief="flat",
                  padx=10, pady=4,
                  command=lambda: (
                      self.app._copy_to_clipboard(
                          "" if value is None else str(value)),
                      win.destroy())).pack(side=tk.LEFT, padx=4)
        tk.Button(btns, text="关闭", font=FONT_MAIN,
                  bg=C_PANEL, fg=C_TEXT2, relief="flat",
                  padx=10, pady=4,
                  command=win.destroy).pack(side=tk.LEFT, padx=4)

        tk.Label(win, text=f"列：{col_name}",
                 font=FONT_BOLD, bg=C_BG, fg=C_TEXT2).pack(
                     anchor="w", padx=12, pady=(10, 2))
        txt = scrolledtext.ScrolledText(
            win, bg="#0d0d1a", fg=C_TEXT, insertbackground=C_TEXT,
            font=FONT_MONO, relief="flat", bd=0,
            highlightthickness=1, highlightbackground=C_BORDER, wrap="word")
        txt.pack(fill=tk.BOTH, expand=True, padx=10, pady=(0, 4))
        txt.insert("1.0", "" if value is None else str(value))

    # ── 关闭 ─────────────────────────────────────────────────────
    def close(self):
        self.app.close_table_tab(self.table_name)

    def _export_excel(self):
        if not self._all_columns:
            return
        path = filedialog.asksaveasfilename(
            title="保存表数据",
            defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx"), ("CSV", "*.csv")],
            initialfile=f"{self.table_name}.xlsx")
        if not path:
            return
        try:
            df = pd.DataFrame(self._filtered,
                              columns=self._all_columns)
            if path.lower().endswith(".csv"):
                df.to_csv(path, index=False, encoding="utf-8-sig")
            else:
                df.to_excel(path, index=False)
            self.lbl_status.configure(
                text=f"✅ 已导出 {len(df)} 行 → {path}", fg=C_GREEN)
        except Exception as e:
            messagebox.showerror("导出失败", str(e))


# ═══════════════════════════════════════════════════════════════
#  主应用类
# ═══════════════════════════════════════════════════════════════
class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Excel → 数据库 通用导入工具")
        self.geometry("1100x720")
        self.minsize(900, 600)
        self.configure(bg=C_BG)

        self._build_style()

        self.engine   = None
        self.engine_db_type = "MySQL"   # 当前已连接引擎对应的方言
        self.files: list[dict] = []
        self.running  = False

        self._build_ui()
        self._bind_clipboard_keys()
        self._apply_loaded_config()

    # ── 样式 ────────────────────────────────────────────────────
    def _build_style(self):
        s = ttk.Style(self)
        s.theme_use("clam")

        s.configure(".",               background=C_BG,    foreground=C_TEXT,
                     font=FONT_MAIN,   borderwidth=0)
        s.configure("TFrame",          background=C_BG)
        s.configure("Panel.TFrame",    background=C_PANEL)
        s.configure("TLabel",          background=C_BG,    foreground=C_TEXT)
        s.configure("Panel.TLabel",    background=C_PANEL, foreground=C_TEXT)
        s.configure("Title.TLabel",    background=C_BG,    foreground=C_TEXT,
                     font=FONT_TITLE)

        for name, fg, bg, abg in [
            ("Accent.TButton", "white",  C_ACCENT,   "#6d62b5"),
            ("Green.TButton",  "white",  "#16a34a",  "#15803d"),
            ("Red.TButton",    "white",  "#dc2626",  "#b91c1c"),
            ("Ghost.TButton",  C_TEXT2,  C_PANEL,    C_BORDER),
        ]:
            s.configure(name, foreground=fg, background=bg,
                         relief="flat", padding=(12, 6))
            s.map(name, background=[("active", abg)])

        s.configure("TEntry",      fieldbackground=C_PANEL, foreground=C_TEXT,
                     insertcolor=C_TEXT, bordercolor=C_BORDER,
                     lightcolor=C_BORDER, darkcolor=C_BORDER)
        s.configure("TCombobox",   fieldbackground=C_PANEL, foreground=C_TEXT,
                     background=C_PANEL, bordercolor=C_BORDER,
                     lightcolor=C_BORDER, darkcolor=C_BORDER,
                     arrowcolor=C_TEXT, padding=(6, 4))
        # readonly 状态下 ttk 会用另一组颜色，必须显式 map
        s.map("TCombobox",
              fieldbackground=[("readonly", C_PANEL),
                               ("disabled", C_PANEL)],
              foreground    =[("readonly", C_TEXT),
                               ("disabled", C_TEXT3)],
              selectbackground=[("readonly", C_PANEL)],
              selectforeground=[("readonly", C_TEXT)],
              background    =[("active",   C_BORDER)])
        # 下拉列表（Listbox）通过 option_add 设置
        self.option_add("*TCombobox*Listbox.background",        C_PANEL)
        self.option_add("*TCombobox*Listbox.foreground",        C_TEXT)
        self.option_add("*TCombobox*Listbox.selectBackground",  C_ACCENT)
        self.option_add("*TCombobox*Listbox.selectForeground",  "white")
        self.option_add("*TCombobox*Listbox.font",              FONT_MAIN)
        s.configure("TNotebook",       background=C_BG,  borderwidth=0)
        s.configure("TNotebook.Tab",   background=C_PANEL, foreground=C_TEXT2,
                     padding=(14, 7))
        s.map("TNotebook.Tab",
              background=[("selected", C_ACCENT)],
              foreground=[("selected", "white")])
        s.configure("Treeview",        background=C_ROW_ODD, foreground=C_TEXT,
                     fieldbackground=C_ROW_ODD, rowheight=26, borderwidth=0)
        s.configure("Treeview.Heading",background=C_PANEL, foreground=C_TEXT2,
                     font=FONT_SMALL,  relief="flat")
        s.map("Treeview", background=[("selected", C_ACCENT)])
        s.configure("TProgressbar",    troughcolor=C_PANEL, background=C_ACCENT,
                     thickness=6)
        s.configure("TScrollbar",      background=C_PANEL, troughcolor=C_BG,
                     arrowcolor=C_TEXT3, borderwidth=0)
        s.configure("TSeparator",      background=C_BORDER)
        s.configure("TCheckbutton",    background=C_PANEL, foreground=C_TEXT)

    # ── 整体布局 ─────────────────────────────────────────────────
    def _build_ui(self):
        self._build_topbar()
        pane = tk.PanedWindow(self, orient=tk.HORIZONTAL,
                              bg=C_BG, sashwidth=5, sashrelief="flat",
                              relief="flat")
        pane.pack(fill=tk.BOTH, expand=True)
        left  = ttk.Frame(pane, style="Panel.TFrame")
        right = ttk.Frame(pane)
        pane.add(left,  minsize=260, width=300)
        pane.add(right, minsize=500)
        self._build_left(left)
        self._build_right(right)

    # ── 顶部栏 ──────────────────────────────────────────────────
    def _build_topbar(self):
        bar = tk.Frame(self, bg=C_PANEL, height=52)
        bar.pack(fill=tk.X)
        bar.pack_propagate(False)
        tk.Label(bar, text="📊", font=("Segoe UI", 18),
                 bg=C_PANEL, fg=C_ACCENT2).pack(side=tk.LEFT, padx=(16, 6), pady=8)
        tk.Label(bar, text="Excel → 数据库 通用导入工具",
                 font=FONT_TITLE, bg=C_PANEL, fg=C_TEXT).pack(side=tk.LEFT)
        self.lbl_conn = tk.Label(bar, text="● 未连接",
                                  font=FONT_SMALL, bg=C_PANEL, fg=C_RED)
        self.lbl_conn.pack(side=tk.RIGHT, padx=20)

    # ── 左侧 ────────────────────────────────────────────────────
    def _build_left(self, parent):
        parent.configure(relief="flat")

        def section(text):
            f = ttk.Frame(parent, style="Panel.TFrame")
            f.pack(fill=tk.X, padx=14, pady=(14, 0))
            tk.Label(f, text=text, font=("Segoe UI", 8, "bold"),
                     bg=C_PANEL, fg=C_TEXT3).pack(anchor="w")
            tk.Frame(parent, bg=C_BORDER, height=1).pack(
                fill=tk.X, padx=14, pady=(2, 8))

        def make_row(label, var, show="", with_browse=False):
            fr = ttk.Frame(parent, style="Panel.TFrame")
            fr.pack(fill=tk.X, padx=14, pady=2)
            tk.Label(fr, text=label, width=7, anchor="w",
                     font=FONT_SMALL, bg=C_PANEL, fg=C_TEXT2).pack(side=tk.LEFT)
            e = tk.Entry(fr, textvariable=var, show=show,
                         bg=C_PANEL, fg=C_TEXT, insertbackground=C_TEXT,
                         relief="flat", highlightthickness=1,
                         highlightbackground=C_BORDER,
                         highlightcolor=C_ACCENT, font=FONT_MAIN)
            e.pack(side=tk.LEFT, fill=tk.X, expand=True, ipady=4)
            browse_btn = None
            if with_browse:
                browse_btn = tk.Button(
                    fr, text="📂", font=FONT_SMALL,
                    bg=C_PANEL, fg=C_TEXT2, relief="flat", cursor="hand2",
                    command=self._browse_sqlite_file)
                browse_btn.pack(side=tk.LEFT, padx=(4, 0))
            return fr, e, browse_btn

        self.v_db_type = tk.StringVar(value="MySQL")
        self.v_host = tk.StringVar(value="localhost")
        self.v_port = tk.StringVar(value="3306")
        self.v_user = tk.StringVar(value="root")
        self.v_pass = tk.StringVar(value="")
        self.v_db   = tk.StringVar(value="")

        section("🔌  数据库连接")

        # 数据库类型选择
        type_fr = ttk.Frame(parent, style="Panel.TFrame")
        type_fr.pack(fill=tk.X, padx=14, pady=2)
        tk.Label(type_fr, text="类型", width=7, anchor="w",
                 font=FONT_SMALL, bg=C_PANEL, fg=C_TEXT2).pack(side=tk.LEFT)
        self.cb_db_type = ttk.Combobox(
            type_fr, textvariable=self.v_db_type,
            values=list(DB_TYPES.keys()), state="readonly", font=FONT_SMALL)
        self.cb_db_type.pack(side=tk.LEFT, fill=tk.X, expand=True, ipady=2)
        self.cb_db_type.bind(
            "<<ComboboxSelected>>", lambda e: self._on_db_type_change())

        self._row_host, _, _ = make_row("Host",  self.v_host)
        self._row_port, _, _ = make_row("Port",  self.v_port)
        self._row_user, _, _ = make_row("用户名", self.v_user)
        self._row_pass, _, _ = make_row("密码",  self.v_pass, show="●")
        self._row_db, self._entry_db, self._browse_btn = make_row(
            "数据库", self.v_db, with_browse=True)
        # 默认 MySQL 不需要浏览按钮
        self._browse_btn.pack_forget()

        bf = ttk.Frame(parent, style="Panel.TFrame")
        bf.pack(fill=tk.X, padx=14, pady=8)
        ttk.Button(bf, text="🔗 测试连接", style="Ghost.TButton",
                   command=self._test_conn).pack(side=tk.LEFT)
        ttk.Button(bf, text="✅ 确认连接", style="Accent.TButton",
                   command=self._connect).pack(side=tk.LEFT, padx=(8, 0))

        section("📋  数据库已有的表")
        tf = tk.Frame(parent, bg=C_PANEL)
        tf.pack(fill=tk.BOTH, expand=True, padx=14, pady=(0, 6))
        self.tree_tables = ttk.Treeview(tf, columns=("rows",),
                                        show="tree headings", height=10,
                                        selectmode="browse")
        self.tree_tables.heading("#0",   text="表名")
        self.tree_tables.heading("rows", text="行数")
        self.tree_tables.column("#0",    width=170)
        self.tree_tables.column("rows",  width=60, anchor="e")
        sb = ttk.Scrollbar(tf, orient=tk.VERTICAL,
                           command=self.tree_tables.yview)
        self.tree_tables.configure(yscrollcommand=sb.set)
        self.tree_tables.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb.pack(side=tk.LEFT, fill=tk.Y)
        self.tree_tables.tag_configure("odd", background=C_ROW_ODD)
        self.tree_tables.tag_configure("evn", background=C_ROW_EVN)

        # 双击 → 切到 SQL Tab 并执行 SELECT
        self.tree_tables.bind("<Double-1>",   self._on_table_double_click)
        # Ctrl+C / Ctrl+C(大写) → 复制表名
        for seq in ("<Control-c>", "<Control-C>"):
            self.tree_tables.bind(seq, self._copy_selected_table_name)
        # 右键菜单
        self.tree_tables.bind("<Button-3>", self._show_table_menu)

        ttk.Button(parent, text="🔄 刷新表列表", style="Ghost.TButton",
                   command=self._refresh_tables).pack(pady=(0, 14))

    # ── 右侧 ────────────────────────────────────────────────────
    def _build_right(self, parent):
        self.notebook = ttk.Notebook(parent)
        nb = self.notebook
        nb.pack(fill=tk.BOTH, expand=True, padx=6, pady=6)
        tab1 = ttk.Frame(nb)
        tab2 = ttk.Frame(nb)
        tab3 = ttk.Frame(nb)
        nb.add(tab1, text="  📥  文件管理与导入  ")
        nb.add(tab2, text="  ⚙️   导入选项  ")
        nb.add(tab3, text="  🧪  SQL 操作  ")
        self._tab_sql = tab3
        self._build_tab_import(tab1)
        self._build_tab_options(tab2)
        self._build_tab_sql(tab3)

        # 固定 Tab，不可关闭
        self._fixed_tab_ids = set(nb.tabs())
        self._table_tabs: dict[str, "TableViewerTab"] = {}

        # 中键 / 右键关闭可关闭 Tab
        nb.bind("<Button-2>", self._notebook_middle_click)
        nb.bind("<Button-3>", self._notebook_right_click)

    # ── 表 Tab 管理 ─────────────────────────────────────────────
    def open_table_tab(self, table_name: str, sql: str | None = None):
        if not self.engine:
            messagebox.showwarning("未连接", "请先连接数据库！")
            return
        # 已开 → 切过去并刷新
        if table_name in self._table_tabs:
            tab = self._table_tabs[table_name]
            self.notebook.select(tab)
            tab.refresh()
            return
        tab = TableViewerTab(self.notebook, self, table_name, sql)
        self.notebook.add(tab, text=f"  📊 {table_name}  ")
        self.notebook.select(tab)
        self._table_tabs[table_name] = tab

    def close_table_tab(self, table_name: str):
        tab = self._table_tabs.pop(table_name, None)
        if tab is None:
            return
        try:
            self.notebook.forget(tab)
        except tk.TclError:
            pass
        tab.destroy()

    def _close_tab_by_index(self, idx: int):
        tabs = self.notebook.tabs()
        if idx < 0 or idx >= len(tabs):
            return
        tab_id = tabs[idx]
        if tab_id in self._fixed_tab_ids:
            return
        widget = self.nametowidget(tab_id)
        if isinstance(widget, TableViewerTab):
            self.close_table_tab(widget.table_name)

    def _notebook_middle_click(self, event):
        try:
            idx = self.notebook.index(f"@{event.x},{event.y}")
        except tk.TclError:
            return
        self._close_tab_by_index(idx)

    def _notebook_right_click(self, event):
        try:
            idx = self.notebook.index(f"@{event.x},{event.y}")
        except tk.TclError:
            return
        tabs = self.notebook.tabs()
        if idx >= len(tabs):
            return
        tab_id = tabs[idx]
        if tab_id in self._fixed_tab_ids:
            return
        menu = tk.Menu(self, tearoff=0,
                       bg=C_PANEL, fg=C_TEXT,
                       activebackground=C_ACCENT,
                       activeforeground="white")
        menu.add_command(label="❌  关闭此标签",
                         command=lambda: self._close_tab_by_index(idx))
        menu.add_command(label="❌  关闭其它标签",
                         command=lambda: self._close_other_tabs(idx))
        menu.add_command(label="❌  关闭所有表标签",
                         command=self._close_all_table_tabs)
        try:
            menu.tk_popup(event.x_root, event.y_root)
        finally:
            menu.grab_release()

    def _close_other_tabs(self, keep_idx: int):
        tabs = list(self.notebook.tabs())
        keep_id = tabs[keep_idx] if keep_idx < len(tabs) else None
        for tab_id in tabs:
            if tab_id == keep_id or tab_id in self._fixed_tab_ids:
                continue
            widget = self.nametowidget(tab_id)
            if isinstance(widget, TableViewerTab):
                self.close_table_tab(widget.table_name)

    def _close_all_table_tabs(self):
        for name in list(self._table_tabs.keys()):
            self.close_table_tab(name)

    # ── Tab1 ────────────────────────────────────────────────────
    def _build_tab_import(self, parent):
        bar = tk.Frame(parent, bg=C_BG, pady=8)
        bar.pack(fill=tk.X, padx=10)
        ttk.Button(bar, text="➕ 添加文件",   style="Accent.TButton",
                   command=self._add_files).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(bar, text="📂 添加文件夹", style="Ghost.TButton",
                   command=self._add_folder).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(bar, text="🗑 移除选中",   style="Ghost.TButton",
                   command=self._remove_selected).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(bar, text="✖ 清空列表",    style="Ghost.TButton",
                   command=self._clear_files).pack(side=tk.LEFT)
        self.lbl_file_count = tk.Label(bar, text="已选 0 个文件",
                                        font=FONT_SMALL, bg=C_BG, fg=C_TEXT2)
        self.lbl_file_count.pack(side=tk.RIGHT)

        lf = tk.Frame(parent, bg=C_BG)
        lf.pack(fill=tk.BOTH, expand=True, padx=10)
        cols = ("name", "size", "sheets", "status")
        self.tree_files = ttk.Treeview(lf, columns=cols,
                                       show="headings", height=12,
                                       selectmode="extended")
        for cid, label, w, anchor in [
            ("name",   "文件名",  320, "w"),
            ("size",   "大小",     70, "e"),
            ("sheets", "Sheet数",  70, "center"),
            ("status", "状态",    120, "center"),
        ]:
            self.tree_files.heading(cid, text=label)
            self.tree_files.column(cid, width=w, anchor=anchor,
                                   stretch=(cid == "name"))
        sb2 = ttk.Scrollbar(lf, orient=tk.VERTICAL,
                            command=self.tree_files.yview)
        self.tree_files.configure(yscrollcommand=sb2.set)
        self.tree_files.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb2.pack(side=tk.LEFT, fill=tk.Y)
        self.tree_files.tag_configure("odd",     background=C_ROW_ODD)
        self.tree_files.tag_configure("evn",     background=C_ROW_EVN)
        self.tree_files.tag_configure("success", foreground=C_GREEN)
        self.tree_files.tag_configure("error",   foreground=C_RED)
        self.tree_files.tag_configure("running", foreground=C_YELLOW)
        # Ctrl+C 复制选中文件的完整路径
        for seq in ("<Control-c>", "<Control-C>"):
            self.tree_files.bind(seq, self._copy_selected_file_path)

        pg = tk.Frame(parent, bg=C_BG)
        pg.pack(fill=tk.X, padx=10, pady=(6, 0))
        self.lbl_progress = tk.Label(pg, text="就绪",
                                      font=FONT_SMALL, bg=C_BG, fg=C_TEXT2)
        self.lbl_progress.pack(anchor="w")
        self.progress = ttk.Progressbar(pg, mode="determinate", length=400)
        self.progress.pack(fill=tk.X, pady=(2, 0))

        br = tk.Frame(parent, bg=C_BG, pady=8)
        br.pack(fill=tk.X, padx=10)
        self.btn_import = ttk.Button(br, text="▶  开始导入",
                                     style="Green.TButton",
                                     command=self._start_import)
        self.btn_import.pack(side=tk.LEFT)
        self.btn_stop = ttk.Button(br, text="⏹ 停止",
                                   style="Red.TButton",
                                   command=self._stop_import,
                                   state="disabled")
        self.btn_stop.pack(side=tk.LEFT, padx=(8, 0))

        tk.Label(parent, text="📋  运行日志",
                 font=("Segoe UI", 9, "bold"),
                 bg=C_BG, fg=C_TEXT3).pack(anchor="w", padx=10)
        self.log = scrolledtext.ScrolledText(
            parent, height=8, bg="#0d0d1a", fg=C_TEXT,
            insertbackground=C_TEXT, font=FONT_MONO,
            relief="flat", bd=0,
            highlightthickness=1, highlightbackground=C_BORDER)
        self.log.pack(fill=tk.X, padx=10, pady=(2, 10))
        self.log.tag_configure("ok",   foreground=C_GREEN)
        self.log.tag_configure("err",  foreground=C_RED)
        self.log.tag_configure("warn", foreground=C_YELLOW)
        self.log.tag_configure("info", foreground=C_TEXT2)
        self.log.tag_configure("head", foreground=C_ACCENT2)

    # ── Tab2 ────────────────────────────────────────────────────
    def _build_tab_options(self, parent):
        def section(text, pady_top=14):
            tk.Label(parent, text=text,
                     font=("Segoe UI", 9, "bold"),
                     bg=C_BG, fg=C_TEXT3).pack(anchor="w", padx=20,
                                                pady=(pady_top, 2))
            tk.Frame(parent, bg=C_BORDER, height=1).pack(
                fill=tk.X, padx=20, pady=(0, 8))

        def opt_row(label, var, tip=""):
            f = tk.Frame(parent, bg=C_BG)
            f.pack(fill=tk.X, padx=20, pady=3)
            tk.Checkbutton(f, text=label, variable=var,
                           bg=C_BG, fg=C_TEXT,
                           activebackground=C_BG, activeforeground=C_TEXT,
                           selectcolor=C_PANEL, font=FONT_MAIN).pack(side=tk.LEFT)
            if tip:
                tk.Label(f, text=tip, font=FONT_SMALL,
                         bg=C_BG, fg=C_TEXT3).pack(side=tk.LEFT, padx=(4, 0))

        self.v_header_row   = tk.IntVar(value=1)
        self.v_skip_empty   = tk.BooleanVar(value=True)
        self.v_clean_cols   = tk.BooleanVar(value=True)
        self.v_add_id       = tk.BooleanVar(value=False)
        self.v_infer_types  = tk.BooleanVar(value=True)
        self.v_chunk        = tk.IntVar(value=1000)

        # 注意：表已存在处理方式已改为导入时弹窗询问，这里不再显示
        section("🔧  数据处理")
        opt_row("自动清理列名（去除空格、特殊字符）", self.v_clean_cols)
        opt_row("跳过完全为空的行",                   self.v_skip_empty)
        opt_row("自动推断列类型（数值 / 日期）",       self.v_infer_types,
                tip="（避免所有列都变成 TEXT）")
        opt_row("自动添加自增 id 列",                 self.v_add_id,
                tip="（在第一列插入 1,2,3… 序号）")

        section("📄  表头设置")
        hf = tk.Frame(parent, bg=C_BG)
        hf.pack(anchor="w", padx=28, pady=(0, 6))
        tk.Label(hf, text="Excel 第", font=FONT_MAIN,
                 bg=C_BG, fg=C_TEXT).pack(side=tk.LEFT)
        tk.Spinbox(hf, from_=1, to=20, textvariable=self.v_header_row,
                   width=4, bg=C_PANEL, fg=C_TEXT,
                   buttonbackground=C_BORDER, font=FONT_MAIN,
                   relief="flat").pack(side=tk.LEFT, padx=4)
        tk.Label(hf, text="行作为列名（默认第1行）",
                 font=FONT_MAIN, bg=C_BG, fg=C_TEXT).pack(side=tk.LEFT)

        section("⚡  性能设置")
        cf = tk.Frame(parent, bg=C_BG)
        cf.pack(anchor="w", padx=28, pady=(0, 6))
        tk.Label(cf, text="每批次插入行数：",
                 font=FONT_MAIN, bg=C_BG, fg=C_TEXT).pack(side=tk.LEFT)
        tk.Spinbox(cf, from_=100, to=10000, increment=100,
                   textvariable=self.v_chunk,
                   width=6, bg=C_PANEL, fg=C_TEXT,
                   buttonbackground=C_BORDER, font=FONT_MAIN,
                   relief="flat").pack(side=tk.LEFT, padx=4)
        tk.Label(cf, text="（数值越大越快，内存占用也越多）",
                 font=FONT_SMALL, bg=C_BG, fg=C_TEXT3).pack(side=tk.LEFT)

        section("💡  说明", pady_top=10)
        tips = [
            "• 支持 MySQL / PostgreSQL / SQLite / SQL Server，左上角"
            "选择类型",
            "• SQLite 选择数据库时点 📂 直接选/新建 .db 文件，无需服务器",
            "• 多 Sheet 文件：导入时会弹窗让你选择要导入哪些 Sheet",
            "• 表已存在：弹窗询问覆盖 / 追加 / 新表 / 跳过",
            "• 列类型推断：抽样 200 行 ≥90% 能转成数值/日期才整列转换",
            "• 连接成功后自动保存到 ~/.excel_to_db_config.json（不含密码）",
        ]
        for t in tips:
            tk.Label(parent, text=t, font=FONT_SMALL,
                     bg=C_BG, fg=C_TEXT2, justify="left").pack(
                         anchor="w", padx=28, pady=1)

        ttk.Button(parent, text="↩ 恢复默认设置", style="Ghost.TButton",
                   command=self._reset_options).pack(padx=20, pady=16, anchor="w")

    # ── Tab3: SQL 操作 ───────────────────────────────────────────
    def _build_tab_sql(self, parent):
        # 上下分栏：上 = 编辑器，下 = 结果
        pane = tk.PanedWindow(parent, orient=tk.VERTICAL,
                              bg=C_BG, sashwidth=4, sashrelief="flat")
        pane.pack(fill=tk.BOTH, expand=True, padx=6, pady=6)

        top = tk.Frame(pane, bg=C_BG)
        bot = tk.Frame(pane, bg=C_BG)
        pane.add(top, minsize=120, height=200)
        pane.add(bot, minsize=160)

        # ── 编辑器 ──
        tk.Label(top, text="📝  SQL 编辑器（多语句用 ; 分隔；最后一条若是 SELECT 会显示结果）",
                 font=("Segoe UI", 9, "bold"),
                 bg=C_BG, fg=C_TEXT3).pack(anchor="w", padx=2, pady=(0, 2))
        self.sql_editor = scrolledtext.ScrolledText(
            top, height=8, bg="#0d0d1a", fg=C_TEXT,
            insertbackground=C_TEXT, font=FONT_MONO,
            relief="flat", bd=0, undo=True,
            highlightthickness=1, highlightbackground=C_BORDER)
        self.sql_editor.pack(fill=tk.BOTH, expand=True, padx=2)
        # 高亮 tag
        self.sql_editor.tag_configure("kw",     foreground="#a78bfa")
        self.sql_editor.tag_configure("str",    foreground="#86efac")
        self.sql_editor.tag_configure("num",    foreground="#fbbf24")
        self.sql_editor.tag_configure("comment",foreground=C_TEXT3,
                                       font=(*FONT_MONO, "italic"))
        self.sql_editor.bind("<KeyRelease>",
                             lambda e: self._highlight_sql())
        # Ctrl+Enter 执行
        self.sql_editor.bind("<Control-Return>",
                             lambda e: (self._sql_execute(), "break"))

        self.sql_editor.insert("1.0", "SELECT * FROM ")

        # ── 工具栏 ──
        bar = tk.Frame(top, bg=C_BG, pady=6)
        bar.pack(fill=tk.X)
        ttk.Button(bar, text="▶  执行 (Ctrl+Enter)",
                   style="Green.TButton",
                   command=self._sql_execute).pack(side=tk.LEFT)
        ttk.Button(bar, text="🗑 清空", style="Ghost.TButton",
                   command=lambda: self.sql_editor.delete("1.0", tk.END)
                   ).pack(side=tk.LEFT, padx=(6, 0))
        ttk.Button(bar, text="📋 历史", style="Ghost.TButton",
                   command=self._sql_show_history).pack(side=tk.LEFT, padx=(6, 0))
        ttk.Button(bar, text="📤 导出 Excel", style="Ghost.TButton",
                   command=self._sql_export_excel).pack(side=tk.LEFT, padx=(6, 0))
        ttk.Button(bar, text="📥 导入文件到此表", style="Accent.TButton",
                   command=self._sql_import_to_table).pack(side=tk.LEFT, padx=(6, 0))
        ttk.Button(bar, text="🤖 问 AI", style="Accent.TButton",
                   command=self._open_ai_chat).pack(side=tk.LEFT, padx=(6, 0))

        tk.Label(bar, text=" 限制行数:", font=FONT_SMALL,
                 bg=C_BG, fg=C_TEXT2).pack(side=tk.LEFT, padx=(12, 2))
        self.v_sql_limit = tk.IntVar(value=1000)
        tk.Spinbox(bar, from_=10, to=100000, increment=100,
                   textvariable=self.v_sql_limit, width=7,
                   bg=C_PANEL, fg=C_TEXT, buttonbackground=C_BORDER,
                   font=FONT_SMALL, relief="flat").pack(side=tk.LEFT)

        # ── 结果 Treeview ──
        rf = tk.Frame(bot, bg=C_BG)
        rf.pack(fill=tk.BOTH, expand=True)
        self.sql_tree = ttk.Treeview(rf, show="headings",
                                      selectmode="extended")
        ysb = ttk.Scrollbar(rf, orient=tk.VERTICAL,
                            command=self.sql_tree.yview)
        xsb = ttk.Scrollbar(rf, orient=tk.HORIZONTAL,
                            command=self.sql_tree.xview)
        self.sql_tree.configure(yscrollcommand=ysb.set,
                                 xscrollcommand=xsb.set)
        self.sql_tree.grid(row=0, column=0, sticky="nsew")
        ysb.grid(row=0, column=1, sticky="ns")
        xsb.grid(row=1, column=0, sticky="ew")
        rf.rowconfigure(0, weight=1)
        rf.columnconfigure(0, weight=1)
        self.sql_tree.tag_configure("odd", background=C_ROW_ODD)
        self.sql_tree.tag_configure("evn", background=C_ROW_EVN)

        # 单击 → 派发：箭头区域排序 / 单元格复制
        self.sql_tree.bind("<Button-1>", self._on_sql_tree_click)
        # Ctrl+C 复制选中行（TSV）/ 右键复制单列 / 双击查看完整内容
        for seq in ("<Control-c>", "<Control-C>"):
            self.sql_tree.bind(seq, self._sql_copy_selection)
        self.sql_tree.bind("<Button-3>", self._sql_show_row_menu)
        self.sql_tree.bind("<Double-1>", self._sql_show_cell_dialog)

        self._sql_sort_col_idx: int | None = None
        self._sql_sort_desc:    bool = False

        # ── 状态栏 ──
        self.lbl_sql_status = tk.Label(
            bot, text="就绪", anchor="w",
            font=FONT_SMALL, bg=C_BG, fg=C_TEXT2)
        self.lbl_sql_status.pack(fill=tk.X, side=tk.BOTTOM, padx=2, pady=4)

        self._sql_history: list = []
        self._sql_last_columns: list = []   # 上次结果的列名
        self._sql_last_rows: list = []      # 上次结果的所有数据
        self._sql_last_table: str | None = None
        self._sql_running = False

        # 加载历史
        cfg = load_config()
        self._sql_history = cfg.get("sql_history", []) or []

        self._highlight_sql()

    # ── SQL 高亮 ─────────────────────────────────────────────────
    _SQL_KEYWORDS = (
        "SELECT INSERT UPDATE DELETE FROM WHERE JOIN LEFT RIGHT INNER OUTER ON "
        "GROUP BY ORDER HAVING LIMIT OFFSET DISTINCT AS AND OR NOT IN LIKE "
        "BETWEEN IS NULL CASE WHEN THEN ELSE END UNION ALL CREATE DROP ALTER "
        "TABLE DATABASE INDEX VIEW INTO VALUES SET TRUNCATE EXISTS PRIMARY KEY "
        "FOREIGN REFERENCES UNIQUE DEFAULT AUTO_INCREMENT IF DESC ASC COUNT "
        "SUM AVG MAX MIN").split()

    def _highlight_sql(self):
        ed = self.sql_editor
        for tag in ("kw", "str", "num", "comment"):
            ed.tag_remove(tag, "1.0", tk.END)
        text_all = ed.get("1.0", tk.END)
        # 关键字
        kw_pattern = r"\b(" + "|".join(self._SQL_KEYWORDS) + r")\b"
        for m in re.finditer(kw_pattern, text_all, re.IGNORECASE):
            ed.tag_add("kw",
                       f"1.0+{m.start()}c",
                       f"1.0+{m.end()}c")
        # 字符串
        for m in re.finditer(r"'[^'\n]*'|\"[^\"\n]*\"", text_all):
            ed.tag_add("str",
                       f"1.0+{m.start()}c",
                       f"1.0+{m.end()}c")
        # 数字
        for m in re.finditer(r"\b\d+(\.\d+)?\b", text_all):
            ed.tag_add("num",
                       f"1.0+{m.start()}c",
                       f"1.0+{m.end()}c")
        # 注释
        for m in re.finditer(r"--[^\n]*", text_all):
            ed.tag_add("comment",
                       f"1.0+{m.start()}c",
                       f"1.0+{m.end()}c")

    # ── 工具：把 SQL 拆成可独立执行的语句 ───────────────────────
    @staticmethod
    def _split_sql(sql: str) -> list[str]:
        out, cur = [], []
        in_s = in_d = False
        i = 0
        while i < len(sql):
            ch = sql[i]
            if ch == "'" and not in_d:
                in_s = not in_s
            elif ch == '"' and not in_s:
                in_d = not in_d
            elif ch == ";" and not in_s and not in_d:
                stmt = "".join(cur).strip()
                if stmt:
                    out.append(stmt)
                cur = []
                i += 1
                continue
            cur.append(ch)
            i += 1
        last = "".join(cur).strip()
        if last:
            out.append(last)
        return out

    @staticmethod
    def _extract_table_name(sql: str) -> str | None:
        """从 SELECT/INSERT/UPDATE/DELETE 里粗略提取主表名。"""
        s = re.sub(r"--[^\n]*", " ", sql)
        s = re.sub(r"/\*.*?\*/", " ", s, flags=re.S)
        for pat in (r"\bFROM\s+([`\"\[]?)([\w一-龥]+)\1",
                    r"\bINTO\s+([`\"\[]?)([\w一-龥]+)\1",
                    r"\bUPDATE\s+([`\"\[]?)([\w一-龥]+)\1"):
            m = re.search(pat, s, re.IGNORECASE)
            if m:
                return m.group(2)
        return None

    # ── AI 助手 ──────────────────────────────────────────────────
    def _open_ai_chat(self):
        # 单例：已开就抬到前面
        existing = getattr(self, "_ai_chat_dlg", None)
        if existing is not None and existing.winfo_exists():
            existing.lift()
            existing.focus_force()
            return
        self._ai_chat_dlg = AIChatDialog(self, self)

    # ── 执行 SQL ─────────────────────────────────────────────────
    def _sql_execute(self):
        if not self.engine:
            messagebox.showwarning("未连接", "请先连接数据库！")
            return
        if self._sql_running:
            return

        # 取选中部分；没有选中就用全部
        try:
            sql = self.sql_editor.get("sel.first", "sel.last").strip()
        except tk.TclError:
            sql = self.sql_editor.get("1.0", tk.END).strip()
        if not sql:
            return

        statements = self._split_sql(sql)
        if not statements:
            return

        # 危险操作二次确认
        last = statements[-1].lstrip().upper()
        danger = ("DROP", "TRUNCATE")
        if any(last.startswith(k) for k in danger) or (
                last.startswith("DELETE") and " WHERE " not in last):
            if not messagebox.askyesno(
                    "⚠️ 危险操作",
                    f"将执行：\n\n{statements[-1][:200]}\n\n确定继续？"):
                return

        self._sql_running = True
        self.lbl_sql_status.configure(
            text="⏳ 执行中…", fg=C_YELLOW)

        # 加历史
        self._sql_history = ([sql] +
                             [h for h in self._sql_history if h != sql])[:20]
        cfg = load_config()
        cfg["sql_history"] = self._sql_history
        save_config(cfg)

        # Tk 变量必须在主线程读取
        try:
            row_limit = max(1, int(self.v_sql_limit.get()))
        except (tk.TclError, ValueError):
            row_limit = 1000

        threading.Thread(
            target=self._sql_execute_thread,
            args=(statements, row_limit),
            daemon=True).start()

    def _sql_execute_thread(self, statements: list[str], row_limit: int):
        import time
        t0 = time.perf_counter()
        last_select_cols = []
        last_select_rows = []
        last_table = None
        affected_total = 0
        select_ran = False
        truncated = False

        try:
            with self.engine.begin() as conn:
                for stmt in statements:
                    is_select = stmt.lstrip().upper().startswith(("SELECT",
                                                                    "SHOW",
                                                                    "DESCRIBE",
                                                                    "DESC ",
                                                                    "EXPLAIN",
                                                                    "PRAGMA",
                                                                    "WITH"))
                    res = conn.execute(text(stmt))
                    if is_select and res.returns_rows:
                        select_ran = True
                        last_select_cols = list(res.keys())
                        last_select_rows = list(res.fetchmany(row_limit))
                        truncated = res.fetchone() is not None
                        last_table = self._extract_table_name(stmt)
                    else:
                        try:
                            affected_total += res.rowcount or 0
                        except Exception:
                            pass

            elapsed = (time.perf_counter() - t0) * 1000
            self.after(0, lambda: self._sql_show_result(
                last_select_cols, last_select_rows,
                affected_total, elapsed,
                last_table, select_ran, len(statements), truncated))
        except Exception as e:
            elapsed = (time.perf_counter() - t0) * 1000
            err = str(e).split("\n")[0][:200]
            self.after(0, lambda: self._sql_show_error(err, elapsed))
        finally:
            self._sql_running = False

    def _sql_show_result(self, cols, rows, affected, elapsed_ms,
                          table, select_ran, n_stmts, truncated=False):
        # 清空旧表
        for it in self.sql_tree.get_children():
            self.sql_tree.delete(it)
        self.sql_tree["columns"] = ()

        if select_ran and cols:
            self._sql_sort_col_idx = None
            self._sql_sort_desc    = False
            self.sql_tree["columns"] = tuple(f"c{i}" for i in range(len(cols)))
            for i, name in enumerate(cols):
                # 不绑 command，只点 ⇅ 才排序
                self.sql_tree.heading(f"c{i}", text=f"{name}  ⇅")
                self.sql_tree.column(f"c{i}", width=130, anchor="w",
                                     stretch=False, minwidth=70)
            self._sql_last_columns = list(cols)
            self._sql_last_rows    = [list(r) for r in rows]
            self._sql_last_table   = table
            self._sql_render_rows()
            self.lbl_sql_status.configure(
                text=(f"✅ {n_stmts} 条语句  返回 {len(rows)} 行"
                      f"{' (已截断，请增大限制行数)' if truncated else ''}"
                      f"  耗时 {elapsed_ms:.0f} ms"
                      + (f"  当前表：{table}" if table else "")),
                fg=C_GREEN)
        else:
            self._sql_last_columns = []
            self._sql_last_rows    = []
            self._sql_last_table   = None
            self.lbl_sql_status.configure(
                text=f"✅ {n_stmts} 条语句执行完成  影响 {affected} 行"
                     f"  耗时 {elapsed_ms:.0f} ms",
                fg=C_GREEN)
            # 写完数据应该刷新一下表列表
            self._refresh_tables()

    def _sql_show_error(self, err: str, elapsed_ms: float):
        # 清空上次的结果，避免误以为是当前 SQL 的输出
        for it in self.sql_tree.get_children():
            self.sql_tree.delete(it)
        self.sql_tree["columns"] = ()
        self.lbl_sql_status.configure(
            text=f"❌ 错误：{err}  耗时 {elapsed_ms:.0f} ms",
            fg=C_RED)
        # 弹窗提醒，免得错过状态栏
        messagebox.showerror("SQL 执行失败", err)

    def _sql_render_rows(self):
        for it in self.sql_tree.get_children():
            self.sql_tree.delete(it)
        for i, row in enumerate(self._sql_last_rows):
            vals = tuple("" if v is None else str(v) for v in row)
            self.sql_tree.insert(
                "", tk.END, values=vals, iid=str(i),
                tags=("odd" if i % 2 == 0 else "evn",))
        # 更新箭头
        for i, name in enumerate(self._sql_last_columns):
            if self._sql_sort_col_idx == i:
                arrow = "↓" if self._sql_sort_desc else "↑"
            else:
                arrow = "⇅"
            self.sql_tree.heading(f"c{i}", text=f"{name}  {arrow}")

    # ── SQL 结果点击派发 ─────────────────────────────────────────
    def _on_sql_tree_click(self, event):
        region = self.sql_tree.identify_region(event.x, event.y)
        if region == "heading":
            col_id = self.sql_tree.identify_column(event.x)
            if not col_id or col_id == "#0":
                return None
            try:
                idx = int(col_id.lstrip("#")) - 1
            except ValueError:
                return None
            if idx < 0 or idx >= len(self._sql_last_columns):
                return None
            right = self._sql_col_right_x(idx, col_id)
            in_arrow = (right is not None
                        and right - 30 <= event.x <= right - 2)
            if in_arrow:
                self._sql_sort_by(idx)
            else:
                self._sql_copy_column_name(idx)
            return "break"
        if region == "cell":
            self._sql_copy_clicked_cell(event)
        return None

    def _sql_copy_column_name(self, idx: int):
        if not (0 <= idx < len(self._sql_last_columns)):
            return
        name = str(self._sql_last_columns[idx])
        self._copy_to_clipboard(name)
        self.lbl_sql_status.configure(
            text=f"✅ 已复制字段名：{name}", fg=C_GREEN)

    def _sql_copy_column_values(self, idx: int):
        if not (0 <= idx < len(self._sql_last_columns)):
            return
        vals = []
        for r in self._sql_last_rows:
            v = r[idx]
            vals.append("" if v is None else str(v))
        self._copy_to_clipboard("\n".join(vals))
        self.lbl_sql_status.configure(
            text=(f"✅ 已复制 [{self._sql_last_columns[idx]}] "
                  f"列共 {len(vals)} 个值"),
            fg=C_GREEN)

    def _sql_set_sort(self, idx: int, desc: bool):
        self._sql_sort_col_idx = idx
        self._sql_sort_desc    = desc
        self._sql_last_rows.sort(
            key=lambda r: sort_key(r[idx]), reverse=desc)
        self._sql_render_rows()

    def _sql_clear_sort(self):
        self._sql_sort_col_idx = None
        self._sql_sort_desc    = False
        self._sql_render_rows()

    def _sql_col_right_x(self, idx: int, col_id: str):
        items = self.sql_tree.get_children()
        if items:
            bb = self.sql_tree.bbox(items[0], col_id)
            if bb:
                return bb[0] + bb[2]
        cols = list(self.sql_tree["columns"])
        x = 0
        for i, c in enumerate(cols):
            x += self.sql_tree.column(c, "width")
            if i == idx:
                return x
        return None

    def _sql_arrow_zone_col_idx(self, event):
        col_id = self.sql_tree.identify_column(event.x)
        if not col_id or col_id == "#0":
            return None
        try:
            idx = int(col_id.lstrip("#")) - 1
        except ValueError:
            return None
        if idx < 0 or idx >= len(self._sql_last_columns):
            return None
        right = self._sql_col_right_x(idx, col_id)
        if right is None:
            return None
        return idx if right - 30 <= event.x <= right - 2 else None

    def _sql_copy_clicked_cell(self, event):
        row_id = self.sql_tree.identify_row(event.y)
        col_id = self.sql_tree.identify_column(event.x)
        if not row_id or not col_id or col_id == "#0":
            return
        try:
            r = int(row_id)
            c = int(col_id.lstrip("#")) - 1
        except ValueError:
            return
        if c < 0 or r < 0 or r >= len(self._sql_last_rows):
            return
        if c >= len(self._sql_last_columns):
            return
        value    = self._sql_last_rows[r][c]
        col_name = self._sql_last_columns[c]
        text_v   = "" if value is None else str(value)
        self._copy_to_clipboard(text_v)
        preview = text_v[:60] + ("…" if len(text_v) > 60 else "")
        if not preview:
            preview = "(空)"
        self.lbl_sql_status.configure(
            text=f"✅ 已复制 [{col_name}] = {preview}", fg=C_GREEN)

    def _sql_sort_by(self, col_idx: int):
        if not self._sql_last_rows:
            return
        if self._sql_sort_col_idx == col_idx:
            self._sql_sort_desc = not self._sql_sort_desc
        else:
            self._sql_sort_col_idx = col_idx
            self._sql_sort_desc    = False
        self._sql_last_rows.sort(
            key=lambda r: sort_key(r[col_idx]),
            reverse=self._sql_sort_desc)
        self._sql_render_rows()

    def _sql_copy_selection(self, event=None):
        sel = self.sql_tree.selection()
        if not sel:
            self.lbl_sql_status.configure(
                text=("ℹ️ 请先选中行 · 或单击单元格复制单值 · "
                      "或单击列名复制字段名"),
                fg=C_YELLOW)
            return "break"
        rows = []
        for iid in sel:
            try:
                i = int(iid)
                if 0 <= i < len(self._sql_last_rows):
                    rows.append(self._sql_last_rows[i])
            except (ValueError, IndexError):
                pass
        if not rows:
            return "break"
        self._copy_to_clipboard(
            rows_to_tsv(self._sql_last_columns, rows))
        self.lbl_sql_status.configure(
            text=f"✅ 已复制 {len(rows)} 行（TSV，可粘到 Excel）", fg=C_GREEN)
        return "break"

    def _sql_show_heading_menu(self, event):
        col_id = self.sql_tree.identify_column(event.x)
        if not col_id or col_id == "#0":
            return
        try:
            idx = int(col_id.lstrip("#")) - 1
        except ValueError:
            return
        if not (0 <= idx < len(self._sql_last_columns)):
            return
        col_name = self._sql_last_columns[idx]
        menu = tk.Menu(self, tearoff=0,
                       bg=C_PANEL, fg=C_TEXT,
                       activebackground=C_ACCENT, activeforeground="white")
        menu.add_command(label=f"📋  复制字段名：{col_name}",
                         command=lambda: self._sql_copy_column_name(idx))
        menu.add_command(
            label=f"📋  复制本列所有值（{len(self._sql_last_rows):,} 行）",
            command=lambda: self._sql_copy_column_values(idx))
        menu.add_separator()
        menu.add_command(label="⬆  升序",
                         command=lambda: self._sql_set_sort(idx, False))
        menu.add_command(label="⬇  降序",
                         command=lambda: self._sql_set_sort(idx, True))
        if self._sql_sort_col_idx is not None:
            menu.add_command(label="✕  取消排序",
                             command=self._sql_clear_sort)
        try:
            menu.tk_popup(event.x_root, event.y_root)
        finally:
            menu.grab_release()

    def _sql_show_row_menu(self, event):
        # 列头右键 → 列级菜单
        if self.sql_tree.identify_region(event.x, event.y) == "heading":
            self._sql_show_heading_menu(event)
            return

        row = self.sql_tree.identify_row(event.y)
        if row and row not in self.sql_tree.selection():
            self.sql_tree.selection_set(row)
        if not self.sql_tree.selection():
            return
        menu = tk.Menu(self, tearoff=0,
                       bg=C_PANEL, fg=C_TEXT,
                       activebackground=C_ACCENT, activeforeground="white")
        menu.add_command(label="📋  复制选中行 (Ctrl+C)",
                         command=lambda: self._sql_copy_selection())

        def make_copy(idx):
            def _do():
                vals = []
                for iid in self.sql_tree.selection():
                    try:
                        i = int(iid)
                        if 0 <= i < len(self._sql_last_rows):
                            v = self._sql_last_rows[i][idx]
                            vals.append("" if v is None else str(v))
                    except (ValueError, IndexError):
                        pass
                if vals:
                    self._copy_to_clipboard("\n".join(vals))
            return _do

        if self._sql_last_columns:
            sub = tk.Menu(menu, tearoff=0, bg=C_PANEL, fg=C_TEXT,
                          activebackground=C_ACCENT,
                          activeforeground="white")
            for i, c in enumerate(self._sql_last_columns):
                sub.add_command(label=str(c), command=make_copy(i))
            menu.add_cascade(label="📋  复制单列…", menu=sub)
        try:
            menu.tk_popup(event.x_root, event.y_root)
        finally:
            menu.grab_release()

    def _sql_show_cell_dialog(self, event):
        row_id = self.sql_tree.identify_row(event.y)
        col_id = self.sql_tree.identify_column(event.x)
        if not row_id or not col_id:
            return
        try:
            r = int(row_id)
            c = int(col_id.lstrip("#")) - 1
            if c < 0:
                return
            value = self._sql_last_rows[r][c]
        except (ValueError, IndexError):
            return
        col_name = (self._sql_last_columns[c]
                    if 0 <= c < len(self._sql_last_columns) else "")

        win = tk.Toplevel(self)
        win.title(f"单元格：{col_name}")
        win.configure(bg=C_BG)
        win.geometry("520x320")
        win.minsize(360, 200)
        win.grab_set()

        btns = tk.Frame(win, bg=C_BG)
        btns.pack(side=tk.BOTTOM, pady=8)
        tk.Button(btns, text="📋 复制内容", font=FONT_MAIN,
                  bg=C_ACCENT, fg="white", relief="flat",
                  padx=10, pady=4,
                  command=lambda: (
                      self._copy_to_clipboard(
                          "" if value is None else str(value)),
                      win.destroy())).pack(side=tk.LEFT, padx=4)
        tk.Button(btns, text="关闭", font=FONT_MAIN,
                  bg=C_PANEL, fg=C_TEXT2, relief="flat",
                  padx=10, pady=4,
                  command=win.destroy).pack(side=tk.LEFT, padx=4)

        tk.Label(win, text=f"列：{col_name}",
                 font=FONT_BOLD, bg=C_BG, fg=C_TEXT2).pack(
                     anchor="w", padx=12, pady=(10, 2))
        txt = scrolledtext.ScrolledText(
            win, bg="#0d0d1a", fg=C_TEXT, insertbackground=C_TEXT,
            font=FONT_MONO, relief="flat", bd=0,
            highlightthickness=1, highlightbackground=C_BORDER, wrap="word")
        txt.pack(fill=tk.BOTH, expand=True, padx=10, pady=(0, 4))
        txt.insert("1.0", "" if value is None else str(value))

    # ── 历史 ─────────────────────────────────────────────────────
    def _sql_show_history(self):
        if not self._sql_history:
            messagebox.showinfo("历史", "暂无历史记录")
            return
        win = tk.Toplevel(self)
        win.title("SQL 历史记录")
        win.configure(bg=C_BG)
        win.geometry("700x400")
        win.minsize(500, 300)
        win.grab_set()

        # 底部按钮
        btn_fr = tk.Frame(win, bg=C_BG)
        btn_fr.pack(side=tk.BOTTOM, pady=10)

        def use():
            sel = lb.curselection()
            if not sel:
                return
            self.sql_editor.delete("1.0", tk.END)
            self.sql_editor.insert("1.0", self._sql_history[sel[0]])
            self._highlight_sql()
            win.destroy()

        def clear_all():
            if messagebox.askyesno("清空", "清空所有 SQL 历史？", parent=win):
                self._sql_history.clear()
                cfg = load_config()
                cfg["sql_history"] = []
                save_config(cfg)
                win.destroy()

        tk.Button(btn_fr, text="  载入到编辑器  ", font=FONT_BOLD,
                  bg=C_ACCENT, fg="white", relief="flat", cursor="hand2",
                  padx=12, pady=6, command=use).pack(side=tk.LEFT, padx=4)
        tk.Button(btn_fr, text="  清空全部  ", font=FONT_MAIN,
                  bg=C_PANEL, fg=C_RED, relief="flat", cursor="hand2",
                  padx=12, pady=6, command=clear_all).pack(side=tk.LEFT, padx=4)
        tk.Button(btn_fr, text="  关闭  ", font=FONT_MAIN,
                  bg=C_PANEL, fg=C_TEXT2, relief="flat", cursor="hand2",
                  padx=12, pady=6,
                  command=win.destroy).pack(side=tk.LEFT, padx=4)

        # 列表
        lf = tk.Frame(win, bg=C_BG)
        lf.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        sb = ttk.Scrollbar(lf, orient=tk.VERTICAL)
        lb = tk.Listbox(lf, bg=C_PANEL, fg=C_TEXT,
                        selectbackground=C_ACCENT, selectforeground="white",
                        font=FONT_MONO, relief="flat",
                        yscrollcommand=sb.set)
        sb.configure(command=lb.yview)
        sb.pack(side=tk.RIGHT, fill=tk.Y)
        lb.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        for h in self._sql_history:
            preview = h.replace("\n", " ")[:120]
            lb.insert(tk.END, preview)
        lb.bind("<Double-1>", lambda e: use())

    # ── 导出 Excel ──────────────────────────────────────────────
    def _sql_export_excel(self):
        if not self._sql_last_columns or not self._sql_last_rows:
            messagebox.showinfo("无数据",
                                "请先执行一条 SELECT 查询，再导出结果。")
            return
        path = filedialog.asksaveasfilename(
            title="保存查询结果",
            defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx"), ("CSV", "*.csv")])
        if not path:
            return
        try:
            df = pd.DataFrame(self._sql_last_rows,
                              columns=self._sql_last_columns)
            if path.lower().endswith(".csv"):
                df.to_csv(path, index=False, encoding="utf-8-sig")
            else:
                df.to_excel(path, index=False)
            self._log(f"已导出 {len(df)} 行 → {path}", "ok")
            messagebox.showinfo("导出完成",
                                f"已导出 {len(df)} 行到：\n{path}")
        except Exception as e:
            messagebox.showerror("导出失败", str(e))

    # ── 导入 Excel 到当前表 ─────────────────────────────────────
    def _sql_import_to_table(self):
        if not self.engine:
            messagebox.showwarning("未连接", "请先连接数据库！")
            return

        # 1) 取目标表名
        target_table = self._sql_last_table
        if not target_table:
            # 试着从当前编辑器内容里提取
            cur_sql = self.sql_editor.get("1.0", tk.END)
            target_table = self._extract_table_name(cur_sql)
        if not target_table:
            target_table = self._ask_table_name()
            if not target_table:
                return

        # 2) 校验表存在
        insp = sa_inspect(self.engine)
        existing = insp.get_table_names()
        if target_table not in existing:
            if not messagebox.askyesno(
                    "表不存在",
                    f"表 [{target_table}] 不存在，是否新建并导入？"):
                return

        # 3) 选 Excel 文件
        path = filedialog.askopenfilename(
            title=f"选择要导入到 [{target_table}] 的 Excel 文件",
            filetypes=[("Excel", "*.xlsx *.xls"), ("所有文件", "*.*")])
        if not path:
            return

        # 4) 选 sheet
        try:
            wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
            sheets = wb.sheetnames
            wb.close()
        except Exception as e:
            messagebox.showerror("读取失败", str(e))
            return
        if not sheets:
            messagebox.showerror("文件错误", "Excel 中没有 Sheet")
            return
        if len(sheets) == 1:
            chosen_sheet = sheets[0]
        else:
            dlg = SheetSelectDialog(self, os.path.basename(path), sheets)
            if not dlg.result:
                return
            chosen_sheet = dlg.result[0]
            if len(dlg.result) > 1:
                self._log(
                    f"多 Sheet 已选 {len(dlg.result)} 个，"
                    f"仅使用第一个 [{chosen_sheet}] 导入到 [{target_table}]",
                    "warn")

        # 5) 选模式
        mode_dlg = ImportModeDialog(self, target_table,
                                     target_table in existing)
        if not mode_dlg.result:
            return
        mode = mode_dlg.result    # "append" / "replace"

        # 6) 后台执行
        self.lbl_sql_status.configure(
            text=f"⏳ 正在导入 {os.path.basename(path)} → {target_table}…",
            fg=C_YELLOW)
        opts = {
            "header":      max(0, self.v_header_row.get() - 1),
            "skip_empty":  self.v_skip_empty.get(),
            "clean_cols":  self.v_clean_cols.get(),
            "add_id":      False,
            "infer_types": self.v_infer_types.get(),
            "chunksize":   self.v_chunk.get(),
        }

        def run():
            try:
                df = self._read_excel_to_df(path, chosen_sheet, opts)
                if df is None or df.empty:
                    self.after(0, lambda: messagebox.showwarning(
                        "无数据", "Sheet 中没有有效数据"))
                    return
                df.to_sql(name=target_table, con=self.engine,
                          if_exists=mode, index=False,
                          chunksize=opts["chunksize"])
                rows = len(df)
                self.after(0, lambda: self._sql_after_import(
                    target_table, rows, mode))
            except Exception as e:
                err = str(e)[:300]
                self.after(0, lambda: messagebox.showerror(
                    "导入失败", err))
                self.after(0, lambda: self.lbl_sql_status.configure(
                    text=f"❌ 导入失败：{err[:100]}", fg=C_RED))

        threading.Thread(target=run, daemon=True).start()

    def _sql_after_import(self, table: str, rows: int, mode: str):
        action = "追加" if mode == "append" else "覆盖"
        self.lbl_sql_status.configure(
            text=f"✅ 已{action} {rows} 行到 [{table}]",
            fg=C_GREEN)
        self._log(f"SQL 面板：{action} {rows} 行到 [{table}]", "ok")
        self._refresh_tables()
        # 自动刷新 SELECT 结果
        if (self._sql_last_table == table and self._sql_last_columns):
            self._sql_execute()

    def _ask_table_name(self) -> str | None:
        """让用户从下拉里挑一张已有表。"""
        insp   = sa_inspect(self.engine)
        tables = sorted(insp.get_table_names())
        if not tables:
            messagebox.showwarning("无表", "数据库中还没有表")
            return None
        win = tk.Toplevel(self)
        win.title("选择目标表")
        win.configure(bg=C_BG)
        win.geometry("360x140")
        win.resizable(False, False)
        win.grab_set()

        result = {"name": None}

        tk.Label(win, text="请选择要导入到的目标表：",
                 font=FONT_MAIN, bg=C_BG, fg=C_TEXT).pack(pady=(16, 6))
        var = tk.StringVar(value=tables[0])
        cb = ttk.Combobox(win, textvariable=var, values=tables,
                          state="readonly")
        cb.pack(padx=20, fill=tk.X)

        def ok():
            result["name"] = var.get()
            win.destroy()

        bf = tk.Frame(win, bg=C_BG)
        bf.pack(side=tk.BOTTOM, pady=12)
        tk.Button(bf, text="  确定  ", font=FONT_BOLD,
                  bg=C_ACCENT, fg="white", relief="flat", padx=12, pady=4,
                  command=ok).pack(side=tk.LEFT, padx=4)
        tk.Button(bf, text="  取消  ", font=FONT_MAIN,
                  bg=C_PANEL, fg=C_TEXT2, relief="flat", padx=12, pady=4,
                  command=win.destroy).pack(side=tk.LEFT, padx=4)
        win.wait_window()
        return result["name"]

    def _read_excel_to_df(self, path: str, sheet: str,
                           opts: dict) -> pd.DataFrame | None:
        """把 _import_one 中读 + 清洗的逻辑抽出来给 SQL 面板复用。"""
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        ws = wb[sheet]
        raw_rows = []
        for row in ws.iter_rows(values_only=True):
            cells = [str(c).strip() if c is not None else "" for c in row]
            while cells and cells[-1] == "":
                cells.pop()
            if cells:
                raw_rows.append(cells)
        wb.close()
        if not raw_rows:
            return None
        max_cols = max(len(r) for r in raw_rows)
        for r in raw_rows:
            while len(r) < max_cols:
                r.append("")
        h = opts["header"]
        if h >= len(raw_rows):
            return None
        col_names = raw_rows[h]
        data_rows = raw_rows[h + 1:]
        if not data_rows:
            return None
        df = pd.DataFrame(data_rows, columns=col_names)
        if opts["skip_empty"]:
            df = df[~(df == "").all(axis=1)].reset_index(drop=True)
        if df.empty:
            return None
        if opts["clean_cols"]:
            df.columns = [
                clean_name(str(c)) if str(c).strip() else f"col_{i}"
                for i, c in enumerate(df.columns)]
            seen, new_cols = {}, []
            for c in df.columns:
                if c in seen:
                    seen[c] += 1
                    new_cols.append(f"{c}_{seen[c]}")
                else:
                    seen[c] = 0
                    new_cols.append(c)
            df.columns = new_cols
        df = df.replace("", None)
        if opts.get("infer_types"):
            df = infer_column_types(df)
        return df

    # ═══════════════════════════════════════════════════════════════
    #  业务逻辑
    # ═══════════════════════════════════════════════════════════════

    def _log(self, msg: str, tag: str = "info"):
        self.log.configure(state="normal")
        self.log.insert(tk.END, f"[{now_str()}]  {msg}\n", tag)
        self.log.see(tk.END)
        self.log.configure(state="disabled")

    def _on_db_type_change(self):
        """切换数据库类型时调整字段和默认端口。"""
        t   = self.v_db_type.get()
        cfg = DB_TYPES.get(t, {})

        # 更新默认端口（仅当当前是默认值或空时）
        new_port = cfg.get("default_port", "")
        if new_port and self.v_port.get() in (
                "", "3306", "5432", "1433"):
            self.v_port.set(new_port)

        if cfg.get("needs_server"):
            # 服务端类型：显示所有字段
            for r in (self._row_host, self._row_port,
                      self._row_user, self._row_pass):
                r.pack(fill=tk.X, padx=14, pady=2,
                       before=self._row_db)
            self._browse_btn.pack_forget()
            # 把"数据库"label 改回去
            self._row_db.pack(fill=tk.X, padx=14, pady=2)
        else:
            # SQLite：隐藏 host/port/user/pass，显示文件浏览按钮
            for r in (self._row_host, self._row_port,
                      self._row_user, self._row_pass):
                r.pack_forget()
            self._browse_btn.pack(side=tk.LEFT, padx=(4, 0))

    def _browse_sqlite_file(self):
        path = filedialog.asksaveasfilename(
            title="选择/创建 SQLite 数据库文件",
            defaultextension=".db",
            filetypes=[("SQLite", "*.db *.sqlite *.sqlite3"),
                       ("所有文件", "*.*")],
            confirmoverwrite=False)
        if path:
            self.v_db.set(path)

    def _check_driver(self, db_type: str):
        cfg = DB_TYPES.get(db_type)
        if not cfg or not cfg.get("driver_pkg"):
            return  # SQLite 内置
        import importlib, subprocess, sys
        try:
            importlib.import_module(cfg["driver_import"])
        except ImportError:
            ans = messagebox.askyesno(
                f"缺少 {db_type} 驱动",
                f"连接 {db_type} 需要安装 {cfg['driver_pkg']}，"
                "是否现在自动安装？")
            if not ans:
                raise RuntimeError(f"未安装 {cfg['driver_pkg']}")
            subprocess.check_call(
                [sys.executable, "-m", "pip", "install", cfg["driver_pkg"]])
            importlib.invalidate_caches()
            importlib.import_module(cfg["driver_import"])

    def _build_url(self):
        import urllib.parse
        t   = self.v_db_type.get()
        cfg = DB_TYPES[t]
        db  = self.v_db.get().strip()
        if not db:
            raise ValueError("数据库名/文件 不能为空")

        if not cfg["needs_server"]:
            # SQLite：仅文件路径
            return cfg["url"].format(db=db)

        h  = self.v_host.get().strip()
        p  = self.v_port.get().strip()
        u  = self.v_user.get().strip()
        pw = self.v_pass.get()
        if not all([h, p, u]):
            raise ValueError("Host / Port / 用户名 不能为空")
        return cfg["url"].format(
            u=urllib.parse.quote_plus(u),
            p=urllib.parse.quote_plus(pw),
            h=h, port=p, db=db)

    def _test_conn(self):
        try:
            self._check_driver(self.v_db_type.get())
            connect_args = ({"connect_timeout": 5}
                            if DB_TYPES[self.v_db_type.get()]["needs_server"]
                            else {})
            eng = create_engine(self._build_url(),
                                connect_args=connect_args)
            with eng.connect() as c:
                c.execute(text("SELECT 1"))
            messagebox.showinfo("连接测试", "✅ 连接成功！")
            self._log("连接测试成功", "ok")
        except Exception as e:
            messagebox.showerror("连接失败", str(e))
            self._log(f"连接测试失败：{e}", "err")

    def _connect(self):
        try:
            self._check_driver(self.v_db_type.get())
            self.engine = create_engine(self._build_url(), pool_pre_ping=True)
            with self.engine.connect() as c:
                c.execute(text("SELECT 1"))
            self.engine_db_type = self.v_db_type.get()
            self.lbl_conn.configure(text="● 已连接", fg=C_GREEN)
            t = self.v_db_type.get()
            target = (self.v_db.get() if not DB_TYPES[t]["needs_server"]
                      else f"{self.v_host.get()}:{self.v_port.get()}"
                           f"/{self.v_db.get()}")
            self._log(f"已连接 ({t}) → {target}", "ok")
            self._save_current_config()
            self._refresh_tables()
        except Exception as e:
            self.engine = None
            self.lbl_conn.configure(text="● 未连接", fg=C_RED)
            messagebox.showerror("连接失败", str(e))
            self._log(f"连接失败：{e}", "err")

    # ── 配置持久化 ─────────────────────────────────────────────
    def _apply_loaded_config(self):
        cfg = load_config()
        if not cfg:
            return
        self.v_db_type.set(cfg.get("db_type", "MySQL"))
        self.v_host.set(cfg.get("host", "localhost"))
        self.v_port.set(cfg.get("port", "3306"))
        self.v_user.set(cfg.get("user", "root"))
        self.v_db.set(cfg.get("db", ""))
        # 不持久化密码
        self._on_db_type_change()

    def _save_current_config(self):
        save_config({
            "db_type": self.v_db_type.get(),
            "host":    self.v_host.get(),
            "port":    self.v_port.get(),
            "user":    self.v_user.get(),
            "db":      self.v_db.get(),
        })

    def _refresh_tables(self):
        if not self.engine:
            return
        for item in self.tree_tables.get_children():
            self.tree_tables.delete(item)
        try:
            insp   = sa_inspect(self.engine)
            tables = insp.get_table_names()
            for i, tbl in enumerate(sorted(tables)):
                try:
                    with self.engine.connect() as c:
                        cnt = c.execute(text(
                            f"SELECT COUNT(*) FROM "
                            f"{quote_ident(tbl, self.engine_db_type)}"
                        )).scalar()
                except Exception:
                    cnt = "?"
                tag = "odd" if i % 2 == 0 else "evn"
                self.tree_tables.insert(
                    "", tk.END, text=f"  {tbl}",
                    values=(f"{cnt:,}" if isinstance(cnt, int) else cnt,),
                    tags=(tag,))
            self._log(f"刷新表列表：共 {len(tables)} 张表", "info")
        except Exception as e:
            self._log(f"刷新失败：{e}", "err")

    # ── 表列表交互 ───────────────────────────────────────────────
    def _selected_table_name(self) -> str | None:
        sel = self.tree_tables.selection()
        if not sel:
            return None
        return self.tree_tables.item(sel[0], "text").strip()

    def _copy_to_clipboard(self, text_value: str):
        self.clipboard_clear()
        self.clipboard_append(text_value)
        # 让剪贴板内容在程序退出后仍保留
        self.update()

    def _copy_selected_table_name(self, event=None):
        name = self._selected_table_name()
        if name:
            self._copy_to_clipboard(name)
            self._log(f"已复制表名：{name}", "info")
        return "break"

    def _copy_select_sql(self):
        name = self._selected_table_name()
        if not name:
            return
        sql = f'SELECT * FROM "{name}" LIMIT 1000'
        self._copy_to_clipboard(sql)
        self._log(f"已复制 SELECT 语句", "info")

    def _on_table_double_click(self, event=None):
        name = self._selected_table_name()
        if not name:
            return
        self.open_table_tab(name)

    def _truncate_selected_table(self):
        name = self._selected_table_name()
        if not name or not self.engine:
            return
        if not messagebox.askyesno(
                "清空确认",
                f"清空表 [{name}] 的所有数据？\n（保留表结构）"):
            return
        try:
            with self.engine.begin() as conn:
                conn.execute(text(
                    f"DELETE FROM {quote_ident(name, self.engine_db_type)}"))
            self._log(f"已清空 [{name}]", "ok")
            self._refresh_tables()
        except Exception as e:
            messagebox.showerror("清空失败", str(e))

    def _drop_selected_table(self):
        name = self._selected_table_name()
        if not name or not self.engine:
            return
        if not messagebox.askyesno(
                "⚠️ 删除确认",
                f"删除表 [{name}]？\n此操作不可恢复！"):
            return
        try:
            with self.engine.begin() as conn:
                conn.execute(text(
                    f"DROP TABLE {quote_ident(name, self.engine_db_type)}"))
            self._log(f"已删除 [{name}]", "warn")
            self._refresh_tables()
        except Exception as e:
            messagebox.showerror("删除失败", str(e))

    def _show_table_menu(self, event):
        # 让点击的行先被选中
        row = self.tree_tables.identify_row(event.y)
        if row:
            self.tree_tables.selection_set(row)
        if not self._selected_table_name():
            return
        menu = tk.Menu(self, tearoff=0,
                       bg=C_PANEL, fg=C_TEXT,
                       activebackground=C_ACCENT, activeforeground="white")
        menu.add_command(label="👁  查看数据 (双击 / 新 Tab)",
                         command=self._on_table_double_click)
        menu.add_separator()
        menu.add_command(label="📋  复制表名 (Ctrl+C)",
                         command=self._copy_selected_table_name)
        menu.add_command(label="📋  复制 SELECT * 语句",
                         command=self._copy_select_sql)
        menu.add_separator()
        menu.add_command(label="🗑  清空数据 (DELETE)",
                         command=self._truncate_selected_table)
        menu.add_command(label="❌  删除表 (DROP)",
                         command=self._drop_selected_table)
        try:
            menu.tk_popup(event.x_root, event.y_root)
        finally:
            menu.grab_release()

    # ── 全局 Ctrl+C/V/X/A（修中文输入法下不灵的问题）────────────
    def _bind_clipboard_keys(self):
        def fire(virtual):
            def _h(e):
                try:
                    e.widget.event_generate(virtual)
                except tk.TclError:
                    pass
                return "break"
            return _h

        def select_all_text(e):
            try:
                e.widget.tag_add("sel", "1.0", "end-1c")
                e.widget.mark_set("insert", "1.0")
            except tk.TclError:
                pass
            return "break"

        def select_all_entry(e):
            try:
                e.widget.select_range(0, "end")
                e.widget.icursor("end")
            except tk.TclError:
                pass
            return "break"

        for cls in ("Entry", "TEntry", "TCombobox"):
            for seq, ev in (("<Control-c>", "<<Copy>>"),
                            ("<Control-C>", "<<Copy>>"),
                            ("<Control-v>", "<<Paste>>"),
                            ("<Control-V>", "<<Paste>>"),
                            ("<Control-x>", "<<Cut>>"),
                            ("<Control-X>", "<<Cut>>")):
                self.bind_class(cls, seq, fire(ev))
            self.bind_class(cls, "<Control-a>", select_all_entry)
            self.bind_class(cls, "<Control-A>", select_all_entry)

        for seq, ev in (("<Control-c>", "<<Copy>>"),
                        ("<Control-C>", "<<Copy>>"),
                        ("<Control-v>", "<<Paste>>"),
                        ("<Control-V>", "<<Paste>>"),
                        ("<Control-x>", "<<Cut>>"),
                        ("<Control-X>", "<<Cut>>")):
            self.bind_class("Text", seq, fire(ev))
        self.bind_class("Text", "<Control-a>", select_all_text)
        self.bind_class("Text", "<Control-A>", select_all_text)

    def _copy_selected_file_path(self, event=None):
        sel = self.tree_files.selection()
        if not sel:
            return "break"
        paths = []
        for iid in sel:
            try:
                idx = int(iid)
                if 0 <= idx < len(self.files):
                    paths.append(self.files[idx]["path"])
            except (ValueError, IndexError):
                pass
        if paths:
            self._copy_to_clipboard("\n".join(paths))
            self._log(f"已复制 {len(paths)} 个文件路径", "info")
        return "break"

    # ── 文件管理 ─────────────────────────────────────────────────
    def _add_files(self):
        paths = filedialog.askopenfilenames(
            title="选择 Excel 文件",
            filetypes=[("Excel 文件", "*.xlsx *.xls"), ("所有文件", "*.*")])
        self._load_paths(paths)

    def _add_folder(self):
        folder = filedialog.askdirectory(title="选择文件夹")
        if not folder:
            return
        paths = []
        for root, _, files in os.walk(folder):
            for f in files:
                if f.lower().endswith((".xlsx", ".xls")) and not f.startswith("~$"):
                    paths.append(os.path.join(root, f))
        self._load_paths(paths)

    def _load_paths(self, paths):
        existing = {f["path"] for f in self.files}
        added = 0
        for p in paths:
            if p in existing or os.path.basename(p).startswith("~$"):
                continue
            size = os.path.getsize(p)
            try:
                xl     = pd.ExcelFile(p)
                sheets = len(xl.sheet_names)
            except Exception:
                sheets = "?"
            self.files.append({
                "path": p, "name": os.path.basename(p),
                "size": size, "sheets": sheets, "status": "待导入",
            })
            added += 1
        self._refresh_file_tree()
        if added:
            self._log(f"添加 {added} 个文件，当前共 {len(self.files)} 个", "info")

    def _refresh_file_tree(self):
        for item in self.tree_files.get_children():
            self.tree_files.delete(item)
        status_tags = {
            "待导入": "", "导入中": "running",
            "✅ 成功": "success", "❌ 失败": "error",
        }
        for i, f in enumerate(self.files):
            tag_row = "odd" if i % 2 == 0 else "evn"
            tag_st  = status_tags.get(f["status"], "")
            tags    = (tag_row, tag_st) if tag_st else (tag_row,)
            self.tree_files.insert(
                "", tk.END, iid=str(i),
                values=(f["name"], fmt_size(f["size"]),
                        f["sheets"], f["status"]),
                tags=tags)
        self.lbl_file_count.configure(text=f"已选 {len(self.files)} 个文件")

    def _remove_selected(self):
        sel = self.tree_files.selection()
        if not sel:
            return
        for i in sorted([int(s) for s in sel], reverse=True):
            self.files.pop(i)
        self._refresh_file_tree()

    def _clear_files(self):
        self.files.clear()
        self._refresh_file_tree()
        self._log("已清空文件列表", "info")

    def _reset_options(self):
        self.v_header_row.set(1)
        self.v_skip_empty.set(True)
        self.v_clean_cols.set(True)
        self.v_add_id.set(False)
        self.v_infer_types.set(True)
        self.v_chunk.set(1000)
        self._log("选项已恢复默认", "info")

    # ── 导入入口 ─────────────────────────────────────────────────
    def _start_import(self):
        if not self.engine:
            messagebox.showwarning("未连接", "请先点击【✅ 确认连接】连接数据库！")
            return
        if not self.files:
            messagebox.showwarning("无文件", "请先添加要导入的 Excel 文件！")
            return
        if self.running:
            return

        # ── 在主线程弹窗收集每个文件要导入哪些 Sheet ──────────────
        plans = []   # list of {path, name, sheets_to_import: [str]}

        for finfo in self.files:
            try:
                wb     = openpyxl.load_workbook(
                    finfo["path"], read_only=True, data_only=True)
                sheets = wb.sheetnames
                wb.close()
            except Exception as e:
                self._log(f"无法读取 {finfo['name']}：{e}", "err")
                continue

            if len(sheets) == 1:
                # 单 Sheet，直接加入，不弹窗
                plans.append({
                    "path":             finfo["path"],
                    "name":             finfo["name"],
                    "sheets_to_import": sheets,
                })
            else:
                # 多 Sheet，弹窗让用户选
                dlg = SheetSelectDialog(self, finfo["name"], sheets)
                if not dlg.result:
                    self._log(f"跳过 {finfo['name']}（未选择任何 Sheet）", "warn")
                    continue
                plans.append({
                    "path":             finfo["path"],
                    "name":             finfo["name"],
                    "sheets_to_import": dlg.result,
                })

        if not plans:
            messagebox.showinfo("提示", "没有可导入的文件。")
            return

        self.running = True
        self.btn_import.configure(state="disabled")
        self.btn_stop.configure(state="normal")

        opts = {
            "header":      max(0, self.v_header_row.get() - 1),
            "skip_empty":  self.v_skip_empty.get(),
            "clean_cols":  self.v_clean_cols.get(),
            "add_id":      self.v_add_id.get(),
            "infer_types": self.v_infer_types.get(),
            "chunksize":   self.v_chunk.get(),
        }

        t = threading.Thread(
            target=self._do_import, args=(plans, opts), daemon=True)
        t.start()

    def _stop_import(self):
        self.running = False
        self._log("用户请求停止导入...", "warn")

    # ── 导入线程 ─────────────────────────────────────────────────
    def _do_import(self, plans: list, opts: dict):
        total   = len(plans)
        success = fail = 0
        # 记录"应用到所有"的冲突策略
        conflict_all: str | None = None

        self._log(f"═══ 开始导入，共 {total} 个文件计划 ═══", "head")
        self.after(0, lambda: self.progress.configure(maximum=total, value=0))

        for idx, plan in enumerate(plans):
            if not self.running:
                break

            # 更新文件列表状态
            for i, f in enumerate(self.files):
                if f["path"] == plan["path"]:
                    self.files[i]["status"] = "导入中"
            self.after(0, self._refresh_file_tree)
            self.after(0, lambda n=plan["name"], i=idx, t=total:
                       self.lbl_progress.configure(
                           text=f"正在处理 {i+1}/{t}：{n}"))

            try:
                results, conflict_all = self._import_one(
                    plan, opts, conflict_all)
                for i, f in enumerate(self.files):
                    if f["path"] == plan["path"]:
                        self.files[i]["status"] = "✅ 成功"
                success += 1
                self._log(
                    f"✅ {plan['name']}  →  "
                    + ", ".join(f"[{r['table']}] {r['rows']} 行"
                                for r in results),
                    "ok")
            except Exception as e:
                for i, f in enumerate(self.files):
                    if f["path"] == plan["path"]:
                        self.files[i]["status"] = "❌ 失败"
                fail += 1
                self._log(f"❌ {plan['name']}  失败：{e}", "err")

            self.after(0, self._refresh_file_tree)
            self.after(0, lambda v=idx+1: self.progress.configure(value=v))

        self._log(
            f"═══ 导入完成  ✅成功 {success}  ❌失败 {fail}"
            f"{'  ⏹已停止' if not self.running else ''} ═══", "head")

        self.running = False
        self.after(0, lambda: self.btn_import.configure(state="normal"))
        self.after(0, lambda: self.btn_stop.configure(state="disabled"))
        self.after(0, self._refresh_tables)
        self.after(0, lambda: self.lbl_progress.configure(text="导入完成"))

    # ── 单文件导入 ───────────────────────────────────────────────
    def _import_one(self, plan: dict, opts: dict,
                    conflict_all: str | None) -> tuple[list, str | None]:
        wb   = openpyxl.load_workbook(
            plan["path"], read_only=True, data_only=True)
        base = clean_name(
            os.path.splitext(os.path.basename(plan["path"]))[0])
        results = []

        for sheet in plan["sheets_to_import"]:
            if sheet not in wb.sheetnames:
                self._log(f"  Sheet [{sheet}] 不存在，跳过", "warn")
                continue

            ws = wb[sheet]

            # 读取所有非空行
            raw_rows = []
            for row in ws.iter_rows(values_only=True):
                cells = [str(c).strip() if c is not None else "" for c in row]
                while cells and cells[-1] == "":
                    cells.pop()
                if cells:
                    raw_rows.append(cells)

            if not raw_rows:
                self._log(f"  跳过空 Sheet：{sheet}", "warn")
                continue

            # 补齐列数
            max_cols = max(len(r) for r in raw_rows)
            for r in raw_rows:
                while len(r) < max_cols:
                    r.append("")

            # 表头
            header_idx = opts["header"]
            if header_idx >= len(raw_rows):
                self._log(f"  [{sheet}] 表头行超出范围，跳过", "warn")
                continue

            col_names = raw_rows[header_idx]
            data_rows = raw_rows[header_idx + 1:]

            if not data_rows:
                self._log(f"  [{sheet}] 只有表头没有数据，跳过", "warn")
                continue

            df = pd.DataFrame(data_rows, columns=col_names)

            # 去全空行
            if opts["skip_empty"]:
                before = len(df)
                df = df[~(df == "").all(axis=1)].reset_index(drop=True)
                removed = before - len(df)
                if removed > 0:
                    self._log(f"  [{sheet}] 去除全空行 {removed} 行", "warn")

            if df.empty:
                self._log(f"  [{sheet}] 无有效数据，跳过", "warn")
                continue

            self._log(
                f"  [{sheet}] 读取到 {len(df)} 行 × {len(df.columns)} 列",
                "info")

            # 清理列名
            if opts["clean_cols"]:
                df.columns = [
                    clean_name(str(c)) if str(c).strip() else f"col_{i}"
                    for i, c in enumerate(df.columns)
                ]
                seen: dict = {}
                new_cols   = []
                for c in df.columns:
                    if c in seen:
                        seen[c] += 1
                        new_cols.append(f"{c}_{seen[c]}")
                    else:
                        seen[c] = 0
                        new_cols.append(c)
                df.columns = new_cols

            # 空字符串 → NULL
            df = df.replace("", None)

            # 自动推断列类型（数值 / 日期）
            if opts.get("infer_types"):
                df = infer_column_types(df)

            # 添加 id 列
            if opts["add_id"]:
                df.insert(0, "id", range(1, len(df) + 1))

            # 表名：单 sheet 文件用文件名，多 sheet 用 文件名_sheet名
            total_sheets = len(plan["sheets_to_import"])
            tname = base if total_sheets == 1 else f"{base}_{clean_name(sheet)}"

            # 检查表是否已存在
            insp           = sa_inspect(self.engine)
            existing_tables = insp.get_table_names()

            if_exists = "replace"   # 默认

            if tname in existing_tables:
                if conflict_all is not None:
                    # 已经选了"应用到所有"
                    action = conflict_all
                else:
                    # 主线程弹窗询问
                    result_holder = [None, False]
                    done_event    = threading.Event()

                    def ask_conflict():
                        try:
                            with self.engine.connect() as c:
                                rows_existing = c.execute(text(
                                    f"SELECT COUNT(*) FROM "
                                    f"{quote_ident(tname, self.engine_db_type)}"
                                )).scalar()
                        except Exception:
                            rows_existing = "?"
                        dlg = ConflictDialog(self, tname, rows_existing)
                        result_holder[0] = dlg.result
                        result_holder[1] = dlg.apply_all
                        done_event.set()

                    self.after(0, ask_conflict)
                    done_event.wait()

                    action = result_holder[0]   # None/replace/append/rename/skip
                    if result_holder[1] and action:
                        conflict_all = action   # 记住，应用到后续所有冲突

                if action is None or action == "skip":
                    self._log(f"  [{tname}] 已存在，跳过", "warn")
                    continue
                elif action == "rename":
                    # 自动找一个不存在的表名
                    suffix = 1
                    new_name = f"{tname}_{suffix}"
                    while new_name in existing_tables:
                        suffix += 1
                        new_name = f"{tname}_{suffix}"
                    self._log(
                        f"  [{tname}] 已存在，导入为新表 [{new_name}]", "warn")
                    tname     = new_name
                    if_exists = "replace"
                elif action == "append":
                    if_exists = "append"
                    self._log(f"  [{tname}] 追加数据", "info")
                elif action == "replace":
                    if_exists = "replace"
                    self._log(f"  [{tname}] 覆盖原表", "warn")

            df.to_sql(
                name=tname,
                con=self.engine,
                if_exists=if_exists,
                index=False,
                chunksize=opts["chunksize"],
            )
            results.append({"table": tname, "rows": len(df)})

        wb.close()

        if not results:
            raise ValueError("所有 Sheet 均为空或被跳过")

        return results, conflict_all


# ═══════════════════════════════════════════════════════════════
#  入口
# ═══════════════════════════════════════════════════════════════
if __name__ == "__main__":
    app = App()
    app.mainloop()