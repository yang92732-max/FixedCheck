# FixedCheck V1

## [🚀 Live Demo — Try FixedCheck Online · 在线体验](https://fixedcheck.onrender.com/)

**No files needed.** Choose **English → Basic comparison** to try the synthetic data. The free Render instance may take a moment to wake up after inactivity.

**无需准备文件。** 选择 **基础核对** 即可体验合成示例。Render 免费实例闲置后会休眠，首次访问请稍候。

[GitHub Repository](https://github.com/yang92732-max/FixedCheck) · [Sample report](examples/report_en.xlsx) · [示例报告](examples/report.xlsx) · [Rules / 核对规则](RULES.md) · [Validation / 验证记录](RELEASE.md)

## Project overview · 项目简介

FixedCheck helps audit and finance teams compare two Excel registers. When reconciling last year’s fixed assets with this year’s, reviewers can see **which records match, what changed and where to find the original entries**. Each finding points back to the source rows in Excel.

FixedCheck 帮助审计和财务人员核对两份 Excel 明细表。比较上年和本年固定资产台账时，可以快速看出**哪些记录能对应、哪些字段发生了变化，以及应该回到原表哪一行核实**。

## Key features · 核心功能

| Task / 任务 | English | 中文 |
|---|---|---|
| Map / 映射 | Pair columns even when headers or column order differ. Review suggested subtotals before excluding them. | 两表可以使用不同表头和列序。系统提示疑似汇总行，经人工确认后才排除。 |
| Match / 关联 | Choose one or more fields as a key. Missing, invalid or duplicate keys go to review. | 自选单字段或联合键。缺失、无效或重复的键进入待核查。 |
| Compare / 比较 | Compare every mapped field on linked rows. Inspect both original values and column names. | 关联后比较全部映射字段，保留两侧原值和原始列名。 |
| Investigate / 核查 | Inspect identifier conflicts and possible links. Candidates never change the main result. | 查看编号冲突及辅助关联依据。候选线索不改变主分类。 |
| Report / 导出 | Compare totals across all included rows. Export review decisions and notes in a five-sheet Excel report in English or Chinese. | 汇总全部有效明细，记录核查状态和备注，导出中文或英文五表 Excel 报告。 |

## Screenshots · 产品截图

### One matched pair, one changed field · 同一编号下的名称变化

In the basic example, row 6 in both sheets has card number CARD0004 and an original cost of 4,000. The name changed from “forklift” to “electric forklift”. The card number links the rows, and the highlighted field shows what a reviewer needs to verify.

年度固定资产核对时，同一台设备可能被改名。基础示例中，两表第 6 行卡片编号都是 CARD0004，原值同为 4,000，名称从“叉车”变为“电动叉车”。按卡片编号可以找到对应记录，再比较所有映射字段，就能看见名称差异。是否为同一项实物仍需核实。

![基础示例第六行的名称差异 · Forklift name change](docs/comparison.png)

### Pairs and individual rows · 关联对与单边记录

The complex example links 32 pairs. Of those, 27 agree on every mapped field and 5 differ across 7 fields. Conflicts and unmatched records are counted in individual source rows.

复杂示例共关联 32 对，其中 27 对全部一致，5 对合计有 7 处字段差异。冲突及未匹配记录按原始行统计。

![复杂示例结果 · 27 identical pairs and 5 changed pairs](docs/results.png)

> Both screenshots were captured in Chrome using a local preview of public mode. The live demo runs on Render.
>
> 两张截图均来自本机 Chrome 的公开模式预览。在线 Demo 已部署到 Render。

## How it works · 操作流程

| Step | English | 中文 |
|---|---|---|
| 1 | Open **Basic comparison**. Confirm the layout and the default mapping. | 选择 **基础核对**，确认数据结构和默认映射。 |
| 2 | Review A17 and B18, then confirm both exclusions together. Check the matching key. | 检查 A 表第 17 行和 B 表第 18 行的合计建议，一次确认排除，再执行匹配预检。 |
| 3 | Select original cost and net value for totals. Run the comparison and open **Matched with differences**. | 勾选原值、净值进行汇总。开始核对，点击 **已关联但存在差异**。 |
| 4 | Inspect row 6, choose a review status and add a note. Export before refreshing. | 展开第 6 行，选择核查状态并填写备注。刷新前请导出报告。 |

Switch languages in the top right to change the report language. Original column names, data and notes stay in their original language.

右上角切换语言后，导出报告沿用当前界面语言。原始表头、业务数据和备注保留原文。

### Expected results · 合成示例预期结果

| Demo / 示例 | Key / 匹配字段 | Exclude / 排除行 | Identical / 一致 | Changed / 差异 | Candidates / 候选 |
|---|---|---|---:|---:|---:|
| [Basic / 基础](examples/basic.md) | Card number / 卡片编号 | A17, B18 | 2 | 8 | 2 |
| [Complex / 复杂](examples/advanced.md) | Card number + asset code / 卡片编号与资产编码 | Both sheets / 两表各 24, 40, 48 | 27 | 5 | 9 |

[Complex report](examples/advanced_report_en.xlsx) · [复杂示例报告](examples/advanced_report.xlsx)

A row found on only one side may reflect a new asset, a disposal, a changed code, an omission or a difference in scope. Review the evidence before drawing a conclusion.

仅一侧存在的记录可作为新增或减少候选，也可能源于改码、漏登或核对范围不同，需要人工判断。

<details>
<summary>详细操作与报告说明 · Detailed review workflow</summary>

### Custom workbooks · 自定义工作簿

1. Select one sheet per workbook. Confirm the header and the first and last data rows. The first 15 rows inform the header suggestion. Changing the layout resets mapping and scope.
2. Map columns, review skipped fields and choose a key. Use text for identifiers and numbers for amounts. Saved mappings require the same headers in the same order.
3. Review suggested exclusions together. You can deselect rows, exclude others manually or restore previously excluded rows.
4. Check whether the key is valid and unique on both sides. A unique key still needs to make business sense.
5. Select numeric fields for optional totals. Conflicts and unmatched rows are included. Blanks are skipped and zeros count. An invalid amount or no valid values makes that side’s total unavailable.
6. Filter by result and review the evidence. Export before rerunning or refreshing to keep your notes.

### 操作步骤

1. 从首页选择示例，或上传 A、B。上传模式不预选键。分别核实工作表、表头及明细起止行，范围改变后重新读取并确认。前 15 行用于建议表头。更换数据结构会重置映射和范围选择。
2. 按列确认自动建议。可编辑标准显示名，保留原列索引。编号建议选文本，核实金额列为数值。选至少一个匹配字段，确认跳过的两侧列。保存字段设置仅在本机浏览器保存最近一套表头与映射，恢复时要求列序相同。汇总单独选择。
3. 预览时如有系统建议，两表集中显示并默认勾选。按原始行号和原因核实，可取消个别建议，再点一次「确认排除所选记录」。未经确认仍参与核对。全部记录及已排除可分表查看，支持手动排除、单条、批量或全部恢复。
4. 查看单列和组合键的有效性与唯一性。含空值、无效值或重复的组合进入待核查。核实哪些字段在业务上能识别同一项记录。
5. 可选汇总只列出映射为数值的字段，默认均不选。选择后核对，或跳过汇总。汇总覆盖全部确认保留的行，包括冲突及单边行。空值单列数量，零值计入。无有效数值或有无法解析的金额时该侧不可汇总。差额按原精度 B 减 A 后显示。
6. 点击统计卡片筛选。关联按对计，冲突按两表原始行计，单边按本侧行计。不可比项另有提示。展开字段映射、核对范围、辅助关联及质量提示核实证据。人工状态与备注按行或关联对导出，刷新或重新核对前请导出。

右上角切换中文或英文，导出沿用当前语言。原始业务列名、文件内容、标准名称、用户备注保持原文。公式仅使用 Excel 保存的结果，无法识别过期缓存。无缓存时请重新计算并保存工作簿。

### Reading the results · 阅读核对结果

Totals show **B − A** rounded to two decimals. A displayed 0.00 can hide a small difference. Check the original values in the details. Blank cells, missing rows and unavailable comparisons are distinct. Recalculate and save formulas in Excel if cached results are missing. Stale caches cannot be detected.

In full candidate records, a column is collapsed only if it is unnamed, unmapped and verifiably blank on both sides at the same position. Expand it to inspect the original layout.

金额汇总按 A、B 两行说明空值与无效值记录数。数值表头与金额共用右边线，窄屏可在表内横向滚动。

辅助关联 → 查看双方完整记录时，仅折叠同一 Excel 列在双方都无标题、未映射、当前两行都有明确空值的字段。在底部展开即可查看原列。单侧有值、零、公式异常或证据不全时保留。此操作仅影响网页展示。

金额和数值右对齐，编号与文本左对齐，状态居中。空值沿用字段对齐。单侧缺值仍列入差异核查，详情标明缺失。双方有效内容不同时显示存在差异。公式无可读缓存时显示不可比，需在 Excel 重算并保存。单边详情标题列出所在表和原始行号，另一侧显示“—”。

差额按 B 表减 A 表计算。未舍入差额为正表示 B 表更高，为负表示 B 表更低，为零表示相等。网页汇总显示两位小数，0.00 可能来自舍入，请通过差异明细查看实际值。

### Excel report · 报告

The five sheets cover the overview, field differences and review, unmatched A, unmatched B, and quality checks and conflicts. The last sheet groups conflicts, quality findings and manual flags, and possible links. Multiple alerts for one row do not increase the main counts. Detail values are exported as text to preserve identifiers and prevent formula execution. Totals use numeric cells where precision allows.

五张表依次为核对总览、字段差异及待核查、A 表未匹配、B 表未匹配、数据质量及匹配冲突。每对差异合并为一行，保留双方原值。第五表按冲突、质量与人工标记、辅助线索分组独立筛选。同一原始行可有多个提示，不计入主分类合计。金额按 Decimal 计算，汇总优先写入 Excel 数值单元格，超过安全精度时使用原值文本。明细原值按文本保留，防止转换编号及执行公式。


</details>

## Tech stack · 技术栈

| Layer / 层次 | English | 中文 |
|---|---|---|
| Python · OpenPyXL · Decimal | Read Excel rows, validate keys, compare mapped values and compute totals. | 读取原始行号、校验键、比较字段并按十进制计算金额。 |
| HTML · CSS · JavaScript | Map columns, adjust scope, review differences and download reports in the browser. | 在浏览器内完成字段映射、范围调整、核查和下载。 |
| WSGI · Gunicorn | Serve HTTP requests and process each reconciliation request in a separate child process. | 通过 WSGI 提供接口，独立子进程处理每次核对请求。 |

**AI-assisted development.** AI helped break down audit scenarios, write code and refine tests. FixedCheck applies deterministic rules at runtime. Reviewers interpret discrepancies and assess whether records describe the same physical asset.

**AI 辅助开发。** AI 用于拆解审计场景、辅助编程与测试迭代。运行时采用确定性业务规则，由核查人员判断差异原因和资产真实性。

## Run locally · 本地运行

From the project root, use Python 3.12 on macOS or Linux.

在解压目录使用 Python 3.12，macOS 或 Linux 执行以下命令。

```bash
python3.12 -m venv .venv
source .venv/bin/activate
python -m pip install -r requirements.txt
python -m unittest -v
python app.py
```

Windows 可使用 `py -3.12 -m venv .venv` 创建环境，再用 `.venv/Scripts/python.exe` 执行最后三条 Python 命令。按 Ctrl+C 停止。

Open [http://127.0.0.1:8521/](http://127.0.0.1:8521/) after starting the server from the project root. Use Python 3.12. On Windows, create the environment with `py -3.12 -m venv .venv` and run the Python commands with `.venv\Scripts\python.exe`. Node.js is only needed for `node tests/ui.cjs`. No npm installation is required.

## Deployment · 部署说明

[FixedCheck V1](https://fixedcheck.onrender.com/) runs on a Render Free web service. After a period of inactivity, the instance sleeps. Allow time for the first request to wake it up.

FixedCheck V1 已部署至 Render 免费 Web Service。闲置一段时间后实例会休眠，首次访问可能需要等待唤醒。

The [Render Blueprint](render.yaml) uses the platform URL and port and disables automatic deployments. The app accepts one host at a time. For a custom domain, set `PUBLIC_ORIGIN` to the exact HTTPS origin without a trailing slash and verify health checks.

仓库中的 Render 配置使用平台提供的网址和端口，并关闭自动部署。应用一次只接受一个主机。使用自定义域名时，应将 PUBLIC_ORIGIN 设为不带尾斜杠的完整 HTTPS 来源，并核实健康检查。

## Privacy & data handling · 隐私与数据处理

**Use the built-in synthetic examples or test workbooks you created. Do not upload real company records, confidential files or personal data.** Keep sensitive information out of filenames, headers and notes as well.

**请使用内置合成示例或自行制作的测试工作簿。不要上传真实企业台账、机密文件或个人信息。** 文件名、表头和备注中也请勿填写敏感内容。

- **Online vs. local.** The live demo processes uploaded workbooks on the Render server over HTTPS. The local version uses your local Python server. The built-in demos read synthetic files on the server and require no uploads.
- **Requests.** Reading, preflight checks, comparison and export each send the selected workbooks. Base64 is only an encoding. Notes are sent only on export. Filenames may appear in the report.
- **Processing.** The app uses in-memory streams and separate child processes. It does not store uploads by their original names or send them to AI or external analytics APIs. Process isolation is not a security sandbox.
- **Retention.** Export can create temporary XML files. The parent process normally cleans up after each request, including errors and timeouts. A host failure or forced shutdown can interrupt cleanup. Saved headers and mappings remain in browser storage. Downloads stay on your device.

- **处理位置。** 在线 Demo 通过 HTTPS 将上传文件交给 Render 云端服务器处理。本地版由本机 Python 服务处理。
- 文件选择后由浏览器暂存，读表、预检、核对和导出各自提交工作簿。Base64 只是编码。备注仅在导出时发送。装载内置示例时服务端直接读取合成文件。
- 后端用独立子进程和内存流处理请求，不按原始文件名保存上传件，不使用共享文件列表、数据库、AI 或外部分析 API。文件名仍可进入报告。独立进程用于隔离任务，不是完整安全沙箱。
- 每个请求使用随机临时目录，报告写入过程可能产生包含业务内容的临时 XML。正常返回、解析失败、子进程异常或超时后由父进程清理，无需等待会话结束。若整机故障或父进程被强制终止，无法保证即时清除。部署时应使用私有临时空间并安排残留清理。
- 浏览器页面在操作期间保留文件与结果。关闭或刷新页面结束当前操作，已发出的请求仍可运行至完成或超时。主动保存的字段设置及表头留在同源 localStorage，下载的报告留在用户设备。共用设备请清理网站数据和下载文件。应用不主动记录文件内容，托管平台、反向代理的日志、缓冲及保留策略须单独评估。
- 仅收非空 .xlsx。每份最多 10,000,000 字节，请求总计不超过 32,000,000 字节（含编码及配置）。每份解压声明量最多 20,000,000 字节、2048 个部件。拒绝不安全名称、加密包和已识别的宏、ActiveX、嵌入对象等。公式不执行，只读取保存的缓存，缺失结果按不可比处理。检查不等于恶意软件扫描。企业正式使用须独立部署并评估数据授权、传输、存储、保留、安全和可用性。

### Input limits · 适用范围

Use flat .xlsx tables with a single header row, one sheet per side. Headers and column positions can differ. Pivot-style layouts and multi-row headers require preparation. Each selected sheet is limited to 10,001 rows, 150 columns and 200,000 cells. Formulas use saved results only.

支持标准单行表头，每侧选择一个工作表。字段名、列序、表头行与起止行可不同。所选工作表最多 10,001 行、150 列、20 万格，须同时满足。暂不支持自动解析多级表头、交叉表、复杂合并布局或 TB。

Each workbook must be nonempty and at most 10 MB. Requests are limited to 32 MB including encoding and settings. Each workbook may declare up to 20 MB uncompressed across at most 2,048 parts. Encrypted files and detected macros, ActiveX controls and embedded objects are rejected. File checks do not replace malware scanning. Enterprise use requires separate deployment and a review of security, logging, retention and resource limits.
