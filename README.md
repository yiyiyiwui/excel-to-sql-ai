# Excel → 数据库 通用导入工具

> 一个把 Excel 数据快速搬进数据库 (MySQL / PostgreSQL / SQLite / SQL Server) 的桌面 GUI 工具，自带 SQL 编辑器、表数据浏览器和 AI 助手。

![Python](https://img.shields.io/badge/Python-3.10+-blue.svg)
![Tkinter](https://img.shields.io/badge/GUI-Tkinter-green.svg)
![License](https://img.shields.io/badge/License-MIT-yellow.svg)
![Platform](https://img.shields.io/badge/Platform-Windows-lightgrey.svg)

---

## 📌 这个工具能干什么

| 痛点 | 这个工具的解决方案 |
|---|---|
| Excel 数据要手动复制到数据库 | 选文件 → 点导入，自动建表 |
| 多 Sheet / 多文件批量处理麻烦 | 一次选一堆，自动识别 Sheet 弹窗确认 |
| 列名带空格 / 中文 / 特殊字符 | 自动清理，全程不用改原文件 |
| 所有列都变成 TEXT / VARCHAR | 自动推断数值 / 日期 / 整型 |
| 不同数据库 SQL 语法不一样 | 表名引号自动按方言 (`MySQL` / `"PG"` / `[SQL Server]`) |
| Excel 里写不出复杂分析 | 内置 SQL 编辑器，跨表 JOIN / 窗口函数任你写 |
| 不会写 SQL | 内置 AI 助手，用中文描述需求自动生成 |

---

## ✨ 功能特性

### 数据导入
- 📥 支持 `.xlsx` / `.xls`，单文件 / 多文件 / 整个文件夹
- 📋 多 Sheet 文件可勾选要导入哪些
- 🔄 表已存在 → 弹窗选择**覆盖 / 追加 / 新表 / 跳过**，可应用到全部
- 🧹 自动清理列名（去空格 / 特殊字符）、跳过空行
- 🎯 列类型自动推断（整型 / 浮点 / 日期 / 字符串）
- 🆔 可选自动加自增 id 列
- ⚡ 批次插入，10w 行级别也快

### 多数据库支持
| 数据库 | 驱动 | 备注 |
|---|---|---|
| MySQL | `pymysql` | 默认 |
| PostgreSQL | `psycopg2-binary` | 按需安装 |
| SQLite | 内置 | **零配置**，单文件即数据库 |
| SQL Server | `pyodbc` | 需要 ODBC Driver 17 |

驱动按需检测和自动安装，第一次连不上会弹窗问你要不要装。

### SQL 编辑器
- 🎨 关键字 / 字符串 / 数字 / 注释 4 色高亮
- ▶ Ctrl+Enter 执行，多语句用 `;` 分隔
- 📜 最近 20 条历史，下拉重载
- 📤 查询结果一键导出 Excel / CSV
- 📥 任意 SQL 查询完直接导入 Excel 数据到当前表
- ⚠️ DROP / TRUNCATE / 无 WHERE 的 DELETE 二次确认

### 表数据浏览器
- 🖱 双击左侧表名 → 打开独立标签页
- 🔍 模糊搜索（任意列）+ 匹配行高亮
- ⇅ 点列名后面的箭头排序（升 / 降切换）
- 📋 点列名复制字段名 / 点单元格复制单值 / 选中行 Ctrl+C 复制 TSV（粘到 Excel 完美对齐）
- 👁 双击单元格查看完整内容（长字段不截断）
- 🖱 右键列头：复制字段名 / 复制本列所有值 / 排序

### 🤖 AI 助手（亮点）
- 用**中文自然语言**描述需求 → 自动生成 SQL
- 自动把当前数据库 schema（表结构）作为上下文喂给 AI
- 多轮对话：可以追问 "改成 top 10" / "再加上客户名"
- 一键 **替换 SQL 编辑器** / **直接执行**
- 支持 **DeepSeek / 智谱 GLM-4-Flash / Moonshot Kimi / Ollama 本地 / 自定义 OpenAI 兼容**
- 配置只存在本地 `~/.excel_to_db_config.json`

### 其它
- 🌙 深色主题（紫 + 暗），眼睛舒服
- 💾 连接配置自动保存（密码不存）
- ⌨️ Ctrl+C / V / X / A 全局可用，中文输入法下也能用
- 📝 实时运行日志 + 进度条

---

## 🚀 快速开始

### 1. 环境

- Python 3.10+
- Windows 10 / 11（其它平台没测过，理论可用）

### 2. 安装依赖

```bash
pip install pandas openpyxl sqlalchemy pymysql
```

按需选装：

```bash
pip install psycopg2-binary    # 用 PostgreSQL
pip install pyodbc             # 用 SQL Server
```

### 3. 启动

```bash
python excel_to_sql_ai.py
```

> 缺依赖会弹窗问要不要自动 `pip install`，懒人友好。

---

## 📖 使用指南

### A. 把 Excel 导入数据库

1. 左侧 "🔌 数据库连接" → 选数据库类型（默认 MySQL）
   - **想直接试用？** 选 **SQLite**，点 📂 任意位置新建一个 `.db` 文件即可，**无需任何服务器**
2. 点 ✅ **确认连接**
3. 切到 "📥 文件管理与导入"
4. ➕ 添加文件 / 📂 添加文件夹（自动扫描 .xlsx / .xls）
5. 在 "⚙ 导入选项" 里调整：表头行 / 是否自动推断类型 / 批次行数 等
6. 点 ▶ **开始导入**
   - 多 Sheet 弹窗选要哪几个
   - 表名冲突弹窗选覆盖 / 追加 / 新表

### B. SQL 操作

切到 "🧪 SQL 操作"：

```sql
-- 多语句用 ; 分隔，最后一条 SELECT 会显示结果
DROP VIEW IF EXISTS sales;
CREATE VIEW sales AS
  SELECT *, '1月' AS 月份 FROM "1月销售"
  UNION ALL SELECT *, '2月' FROM "2月销售";

SELECT 月份, SUM(金额) FROM sales GROUP BY 月份;
```

- Ctrl+Enter 执行
- 结果区点列头 ⇅ 排序、点单元格复制单值
- 点 📤 导出 Excel
- 点 🤖 问 AI 让 AI 帮你写

### C. 看表数据

- 左下"📋 数据库已有的表" → **双击** → 新开标签页
- 顶部 🔍 搜索框模糊匹配 + 高亮命中行
- 列头右键 → 复制字段名 / 复制本列所有值 / 排序
- 单击单元格 = 复制此格的值

### D. AI 助手

详见下面的 [🤖 AI 集成详解](#-ai-集成详解)。

---

## 🤖 AI 集成详解

### 为什么需要 AI

不会写 SQL 也能玩转数据库分析。比如导入完销售数据后，对 AI 说：

> 帮我查询每个客户的订单数和总金额，按金额倒序，显示前 10

AI 会自动：
1. 读取当前数据库的所有表和列
2. 生成符合方言的 SQL
3. 你点一下"▶ 直接执行"就出结果

### 注册 API Key（任选其一，都免费）

| 服务商 | 推荐度 | 注册地址 |
|---|---|---|
| **DeepSeek** | ⭐⭐⭐⭐⭐ 写 SQL 最强 | https://platform.deepseek.com/api_keys |
| **智谱 GLM-4-Flash** | ⭐⭐⭐⭐ 完全免费 | https://open.bigmodel.cn/usercenter/proj-mgmt/apikeys |
| **Moonshot Kimi** | ⭐⭐⭐⭐ 新人 15 元额度 | https://platform.moonshot.cn/console/api-keys |
| **Ollama 本地** | ⭐⭐⭐ 完全离线 | https://ollama.com/download |

### 配置步骤

1. SQL 操作 Tab 点 **🤖 问 AI**
2. 弹窗右上 **⚙ 设置**
3. 选服务商，粘贴 API Key
4. 点 **🔗 测试** 看到 ✅ 表示通了
5. **💾 保存**

### 用 Ollama 完全本地

```bash
# 1. 安装 Ollama: https://ollama.com/download
# 2. 拉一个支持中文 + SQL 的模型
ollama pull qwen2.5:7b

# 3. 工具里选 "Ollama (本地, 无需 Key)"，API Key 留空
```

数据完全不出本机，适合敏感场景。

### 隐私说明

- API Key 明文存本地配置 `~/.excel_to_db_config.json`
- 每次提问会发送**当前数据库 schema**（表名 + 列名 + 类型，**不含具体数据**）给 AI
- AI 返回的 SQL **不会自动执行**，需要你手动点

---

## 📦 打包为 exe

### 用 PyInstaller

```bash
pip install pyinstaller
```

最简版（带控制台调试）：
```bash
pyinstaller --onefile --name "Excel导入工具" excel_to_sql_ai.py
```

发布版（隐藏控制台）：
```bash
pyinstaller --onefile --noconsole --name "Excel导入工具" excel_to_sql_ai.py
```

完整版（带图标 + 隐藏控制台）：
```bash
pyinstaller --onefile --noconsole ^
    --name "Excel导入工具" ^
    --icon=app.ico ^
    --collect-all sqlalchemy ^
    --collect-all openpyxl ^
    excel_to_sql_ai.py
```

打包好的 `.exe` 在 `dist/` 目录，**单文件可直接发**给同事，对方电脑不需要装 Python。

### 体积优化

PyInstaller 默认会带很多不必要的库，约 40+ MB。可优化：

```bash
pip install pyinstaller upx-ucl

# 用 UPX 压缩（约能再压 30%）
pyinstaller --onefile --noconsole ^
    --name "Excel导入工具" ^
    --upx-dir=C:\path\to\upx ^
    excel_to_sql_ai.py
```

### 常见坑

- **打包后启动慢**：onefile 解压需要时间，可以改用 `--onedir`，启动更快但是文件夹形式
- **缺 dll**：加 `--hidden-import` 显式声明，比如 `--hidden-import=sqlalchemy.dialects.sqlite`
- **权限问题**：先关杀毒软件再打包（PyInstaller 容易被误报）

---

## 🔧 技术栈

| 组件 | 用途 |
|---|---|
| `tkinter` + `ttk` | GUI（Python 内置） |
| `pandas` | DataFrame 读取 / 类型推断 |
| `openpyxl` | Excel 文件读取 |
| `SQLAlchemy` | 数据库抽象层（统一支持 4 种数据库） |
| `pymysql` | MySQL 驱动 |
| `psycopg2-binary` | PostgreSQL 驱动（可选） |
| `pyodbc` | SQL Server 驱动（可选） |
| `urllib.request` | AI 接口调用（**零额外依赖**） |

---

## 📁 项目结构

```
excel导入数据库/
├── excel_to_sql_ai.py     # 主程序（单文件）
├── README.md             # 本文档
├── 2024年销售明细.xlsx    # 测试数据：4 个 Sheet 的销售数据
└── 产品客户主数据.xlsx    # 测试数据：3 个 Sheet 的主数据表
```

---

## 🐛 已知问题

- 高 DPI 下部分弹窗按钮可能有遮挡 —— 已通过 `side=BOTTOM` 优先 pack 修复
- 中文输入法下 Ctrl+C/V 偶尔不灵 —— 已通过 `bind_class` 强制注册修复
- AI 返回的 SQL 偶尔表名引号方言不对 —— 已在系统 prompt 里明确告知方言

---

## 🤝 贡献

PR / Issue 欢迎。建议方向：

- [ ] macOS / Linux 适配测试
- [ ] 更多数据库支持（Oracle / DM / GaussDB）
- [ ] 数据导出回 Excel 时保留原表头格式
- [ ] SQL 编辑器加自动补全
- [ ] AI 助手支持 RAG（在大型 schema 下检索相关表）

---

## 📄 许可证

MIT License — 可商用 / 可改 / 可私有发行，保留版权声明即可。

---

## 💬 致谢

- [SQLAlchemy](https://www.sqlalchemy.org/) — 跨方言能力的灵魂
- [pandas](https://pandas.pydata.org/) — 类型推断的工具箱
- [DeepSeek](https://www.deepseek.com/) / [智谱 AI](https://open.bigmodel.cn/) — 让普通用户也能用 AI 写 SQL
