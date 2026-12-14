# AI Product Studio｜工程变更工作台

面向小型制造团队的产品工程师和项目协调员，用一个本机工作台把 **BOM 改了什么、谁验证过、历史版本是什么** 说清楚。项目来自对工程变更流程的观察；公开演示仅用合成资料，不代表任何企业或客户系统。

**为什么做：** 当 BOM、工程变更单和作业指导书分别存放在 Excel 里，容易出现上游一升版、旧组装单就跟着变，或「做过复验」被当成「核验通过」。本项目把版本和验收规则放进同一条可追溯流程。

| 产品决策 | 可演示结果 |
| :--- | :--- |
| 组装锁定注塑件的具体历史版本，不引用「永远最新」 | 上游 A0→A1 时组装仍引用 A0，只提示新版本；人主动改绑才新增组装 BOM 和一条 ECN |
| 将已执行与已通过分开 | 现场核验失败保留记录并进入待复验；通过才结案 |
| 保持 Excel 在交付链上 | 预览后人工确认再保存；旧版和新版可分别导出；单位用量保留 Excel 公式 |
| 本机处理工程数据 | 默认只监听回环地址；外部模型入口在服务端禁用，演示无需 API Key |

## 运行与演示

需要 Python 3.10+、浏览器，以及安装依赖时能访问 Python 包索引。没有 Python 时先安装并在新终端确认版本；VS Code 插件不是解释器。下列命令在仓库根目录执行。

**Windows PowerShell**

~~~powershell
py -3 --version
py -3 -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe -B app.py --port 8765 --database .\data\demo.sqlite3
~~~

若只有 `python` 而没有 `py`，用 `python` 替换前两行的 `py -3`。也可以用 `Start-Studio.ps1` 指定解释器、端口和演示数据库；无须改全局执行策略。

**macOS / Linux**

~~~sh
python3 --version
python3 -m venv .venv
.venv/bin/python -m pip install -r requirements.txt
.venv/bin/python -B app.py --port 8765 --database ./data/demo.sqlite3
~~~

打开 [127.0.0.1:8765](http://127.0.0.1:8765/)。首次启动会生成合成注塑 BOM；端口占用时改 `--port`。保持终端运行；按 Ctrl+C 停止。不要用真实业务数据试跑，或把服务通过隧道、端口转发暴露出去。

**三分钟演示：** 选演示注塑件 → 查看历史 BOM → 在草稿里改用量并确认生成变更 → 在 ECN 中查看差异、发放及接收记录 → 先填核验失败、再填通过 → 下载 Excel 复核。组装历史锁定可用下面的自动化用例复现。

![AI Product Studio - DEMO](docs/media/studio-demo.png)

## 系统架构

~~~mermaid
flowchart LR
    Excel["Excel 工作簿"] --> UI["浏览器本地界面"]
    UI -->|预览、人工确认、保存| API["Python HTTP API"]
    API --> Rules["BOM 规则和 ECN 状态转换"]
    Rules --> SQLite["SQLite 历史快照"]
    SQLite -->|按版本读取| Export["openpyxl 导出 XLSX"]
~~~

前端是 HTML/CSS/JavaScript；后端使用 Python 标准库 HTTP 服务和 SQLite；openpyxl、Pillow 处理工作簿和图像。单机单用户演示，不做账号权限、云部署、全工段 ERP 或生产现场验收。项目名包含 AI，但当前公开演示不依赖模型，也不是 Agent。

## 测试与产品复盘

在项目根目录用虚拟环境解释器运行：

~~~text
python -B -m unittest discover -v
python -B acceptance_cases.py --carton
~~~

单元测试覆盖单位用量、导出公式、版本及 ECN 状态；端到端用例通过回环 HTTP 与独立临时库跑合成流程。受支持的 Windows Edge 可额外运行 `python -B browser_acceptance.py --assembly`；这不是可选浏览器以外环境的验收承诺。参阅 [产品与技术决策](docs/PRODUCT-CASE.md) 和 [复现与验收口径](docs/VERIFICATION.md)。
