# FixedCheck V1 · Excel 双表核对

**找出两份台账之间的变化，并把每项差异追溯到原始 Excel 行。**

FixedCheck helps reviewers reconcile two Excel registers. Match rows using one or more fields, inspect changes side by side, and export a five-sheet report with source rows and review notes.

[基础示例报告](examples/report.xlsx) · [English report](examples/report_en.xlsx) · [核对规则](RULES.md) · [验证记录](RELEASE.md)

## 从一条名称变化开始 · A change worth checking

年度固定资产核对时，同一台设备可能被改名。基础示例中，两表第 6 行卡片编号都是 CARD0004，原值同为 4,000，名称从“叉车”变为“电动叉车”。按卡片编号可以找到对应记录，再比较所有映射字段，就能看见名称差异。是否为同一项实物仍需核实。

![基础示例第六行的名称差异 · Forklift name change](docs/comparison.png)

## 快速体验 · Quick tour

目前提供本地运行版本。仓库中包含两套合成示例，无需准备文件。公网地址尚未发布。

1. 按下方步骤启动，在首页选择 **基础核对**，确认数据结构和默认映射。
2. 查看 A17、B18 两条合计建议，一次确认排除，再预检。选择原值、净值并开始核对。
3. 点击 **已关联但存在差异**，展开第 6 行。选择核查状态、填写备注并导出。右上角切换 English 后可下载英文报告。
4. 选择 **复杂核对** 体验联合键冲突、缺失字段和多条候选。候选不改变主分类，单边记录只能作为新增或减少的线索。

**English walkthrough.** Start locally, open the app and choose English. Select Basic comparison, confirm the mapping and review both suggested totals. Confirm exclusions, check the key, select the numeric fields and run the comparison. Open the eight changed pairs and inspect row 6. Add a note and export before refreshing. Complex review demonstrates duplicate keys and possible links. Candidate links are never counted as confirmed matches.

![复杂示例结果 · 27 identical pairs and 5 changed pairs](docs/results.png)

> 以上截图来自本地公开模式预览，用于展示产品功能和操作流程。目前尚未完成 Render 公网部署，截图不代表线上服务已经开放。
>
> These screenshots were captured in a local preview simulating the public mode. They demonstrate the product interface and workflow. Render deployment has not yet been completed, and the screenshots do not represent a live public service.

## 技术与业务边界 · How it works

- **Python / OpenPyXL / Decimal** 读取原始行号、执行联合键唯一性检查、比较已映射字段并生成五张工作表。
- **HTML / CSS / JavaScript** 实现双语操作、字段映射、排除与恢复、核查及下载。Python WSGI 接口按请求隔离文件处理，Linux 部署入口为 Gunicorn。
- **AI-assisted development** 用于拆解审计场景、编程与测试迭代。运行时使用确定性业务规则，审计人员负责判断资产真实性和差异原因。No AI service receives workbooks or decides whether an asset is genuine.

## 本地启动 · Run locally

在解压目录使用 Python 3.12，macOS 或 Linux 执行以下命令。

```bash
python3.12 -m venv .venv
source .venv/bin/activate
python -m pip install -r requirements.txt
python -m unittest -v
python app.py
```

Windows 可使用 py -3.12 -m venv .venv 创建环境，再用 .venv/Scripts/python.exe 执行后三条 Python 命令。按 Ctrl+C 停止。


Open [http://127.0.0.1:8521/](http://127.0.0.1:8521/) after starting the server from the project root. Use Python 3.12. On Windows, create the environment with `py -3.12 -m venv .venv` and run the Python commands with `.venv\Scripts\python.exe`. Node.js is only needed for `node tests/ui.cjs`. No npm installation is required.

## 两套合成示例

| 入口 | 匹配字段 | 人工排除 | 预期 |
|---|---|---|---|
| 基础核对 | 卡片编号 | A17、B18 | 一致 2 对，差异 8 对，候选 2 对 |
| 复杂核对 | 卡片编号与资产编码 | 双方各 24、40、48 行 | 一致 27 对，差异 5 对，候选 9 对 |

[基础案例清单](examples/basic.md) · [复杂案例清单](examples/advanced.md) · [复杂报告](examples/advanced_report.xlsx) · [English report](examples/advanced_report_en.xlsx)

## 适用范围 · Limits

支持标准单行表头，每侧选择一个工作表。字段名、列序、表头行与起止行可不同。所选工作表最多 10,001 行、150 列、20 万格，须同时满足。暂不支持自动解析多级表头、交叉表、复杂合并布局或 TB。仅 A 或仅 B 出现的资产还可能涉及漏登、改码或范围差异。

Use flat .xlsx tables with a single header row, one sheet per side. Headers and column positions can differ. Pivot-style layouts and multi-row headers require preparation. Each selected sheet is limited to 10,001 rows, 150 columns and 200,000 cells. Formulas use saved results only.

## Data Privacy & Security

**公开模式保留两套示例和自定义双表上传。仅使用自制或充分匿名化的测试数据。** 不要上传企业机密、个人信息、凭证或真实台账，也不要在文件名、表头和备注中填写敏感内容。推荐先体验内置示例。

This is a public portfolio demo. Uploaded Excel files are processed on a cloud server. Please use sample or anonymised data. Do not upload confidential business information or personal data.

- 默认本地模式在本机 Python 服务处理。公开模式部署后，文件会经同源 HTTPS 请求交给托管环境。当前尚未对外部署。公开模式预览只模拟提示，并不连接云端。
- 文件选择后由浏览器暂存，读表、预检、核对和导出各自提交工作簿。Base64 只是编码。备注仅在导出时发送。装载内置示例时服务端直接读取合成文件。
- 后端用独立子进程和内存流处理请求，不按原始文件名保存上传件，不使用共享文件列表、数据库、AI 或外部分析 API。文件名仍可进入报告。独立进程用于隔离任务，不是完整安全沙箱。
- 每个请求使用随机临时目录，报告写入过程可能产生包含业务内容的临时 XML。正常返回、解析失败、子进程异常或超时后由父进程清理，无需等待会话结束。若整机故障或父进程被强制终止，无法保证即时清除。部署时应使用私有临时空间并安排残留清理。
- 浏览器页面在操作期间保留文件与结果。关闭或刷新页面结束当前操作，已发出的请求仍可运行至完成或超时。主动保存的字段设置及表头留在同源 localStorage，下载的报告留在用户设备。共用设备请清理网站数据和下载文件。应用不主动记录文件内容，托管平台、反向代理的日志、缓冲及保留策略须单独评估。
- 仅收非空 .xlsx。每份最多 10,000,000 字节，请求总计不超过 32,000,000 字节（含编码及配置）。每份解压声明量最多 20,000,000 字节、2048 个部件。拒绝不安全名称、加密包和已识别的宏、ActiveX、嵌入对象等。公式不执行，只读取保存的缓存，缺失结果按不可比处理。检查不等于恶意软件扫描。企业正式使用须独立部署并评估数据授权、传输、存储、保留、安全和可用性。

Each request sends workbook data to the selected server. Files are processed in isolated child processes. Temporary export files are normally cleared after each request. A host failure can interrupt cleanup. Saved mapping preferences remain in browser storage and downloaded reports stay on your device. Use test data only, up to 10 MB per workbook. Enterprise use requires a separate deployment and security review.

<details>
<summary>详细操作与报告说明 · Detailed review workflow</summary>

## 操作步骤

1. 从首页选择示例，或上传 A、B。上传模式不预选键。分别核实工作表、表头及明细起止行，范围改变后重新读取并确认。前 15 行用于建议表头。更换数据结构会重置映射和范围选择。
2. 按列确认自动建议。可编辑标准显示名，保留原列索引。编号建议选文本，核实金额列为数值。选至少一个匹配字段，确认跳过的两侧列。保存字段设置仅在本机浏览器保存最近一套表头与映射，恢复时要求列序相同。汇总单独选择。
3. 预览时如有系统建议，两表集中显示并默认勾选。按原始行号和原因核实，可取消个别建议，再点一次「确认排除所选记录」。未经确认仍参与核对。全部记录及已排除可分表查看，支持手动排除、单条、批量或全部恢复。
4. 查看单列和组合键的有效性与唯一性。含空值、无效值或重复的组合进入待核查。核实哪些字段在业务上能识别同一项记录。
5. 可选汇总只列出映射为数值的字段，默认均不选。选择后核对，或跳过汇总。汇总覆盖全部确认保留的行，包括冲突及单边行。空值单列数量，零值计入。无有效数值或有无法解析的金额时该侧不可汇总。差额按原精度 B 减 A 后显示。
6. 点击统计卡片筛选。关联按对计，冲突按两表原始行计，单边按本侧行计。不可比项另有提示。展开字段映射、核对范围、辅助关联及质量提示核实证据。人工状态与备注按行或关联对导出，刷新或重新核对前请导出。

右上角切换中文或英文，导出沿用当前语言。原始业务列名、文件内容、标准名称、用户备注保持原文。公式仅使用 Excel 保存的结果，无法识别过期缓存。无缓存时请重新计算并保存工作簿。

## 阅读核对结果

金额汇总按 A、B 两行说明空值与无效值记录数。数值表头与金额共用右边线，窄屏可在表内横向滚动。

辅助关联 → 查看双方完整记录时，仅折叠同一 Excel 列在双方都无标题、未映射、当前两行都有明确空值的字段。在底部展开即可查看原列。单侧有值、零、公式异常或证据不全时保留。此操作仅影响网页展示。

金额和数值右对齐，编号与文本左对齐，状态居中。空值沿用字段对齐。单侧缺值仍列入差异核查，详情标明缺失。双方有效内容不同时显示存在差异。公式无可读缓存时显示不可比，需在 Excel 重算并保存。单边详情标题列出所在表和原始行号，另一侧显示“—”。

差额按 B 表减 A 表计算。未舍入差额为正表示 B 表更高，为负表示 B 表更低，为零表示相等。网页汇总显示两位小数，0.00 可能来自舍入，请通过差异明细查看实际值。

## 报告

五张表依次为核对总览、字段差异及待核查、A 表未匹配、B 表未匹配、数据质量及匹配冲突。每对差异合并为一行，保留双方原值。第五表按冲突、质量与人工标记、辅助线索分组独立筛选。同一原始行可有多个提示，不计入主分类合计。金额按 Decimal 计算，汇总优先写入 Excel 数值单元格，超过安全精度时使用原值文本。明细原值按文本保留，防止转换编号及执行公式。


</details>

## 部署准备 · Deployment

[render.yaml](render.yaml) 提供部署配置，未连接或部署服务。默认使用平台 HTTPS 子域名，单一来源校验，自动部署关闭。镜像外无需预置 Excel 路径或 API 密钥。上线前复核内存、上传代理、限流、日志与异常清理。

The Render Blueprint uses the platform URL and port. If you configure a custom domain, set PUBLIC_ORIGIN to the exact HTTPS origin without a trailing slash and verify health checks. The app accepts one host at a time. Validate proxy settings, timeouts and request limits before enabling public traffic.
