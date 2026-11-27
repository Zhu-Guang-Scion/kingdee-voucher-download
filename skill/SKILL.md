---
name: kingdee-voucher-download
description: 金蝶云苍穹财务共享中心凭证附件批量下载与收入合同检查。从用户预填的 Excel 任务模板（仅需公司/凭证编号）批量下载记账凭证的发票/银行回单/源单附件，按 公司/所属科目和审计程序/凭证号 目录归档，输出任务模板副本与"输出产物清单.xlsx"；可对已下载批次做收入合同检查及真实性测试（OCR 取数+原文回验）。系统地址经环境变量 KINGDEE_BASE_HOST 或 本地配置.ini 配置，工具代码在配套工具包内。当用户要求批量下载金蝶云/财务共享系统的凭证附件、发票、回单、源单，或对已下载批次做收入合同检查时使用。
---

# 金蝶云凭证附件批量下载

自动化金蝶云苍穹财务共享中心的凭证附件下载（纯 API 主路径 + UI 降级兜底）。
**本 skill 是操作规程；工具代码在配套的工具包内**（分发方提供 zip，解压后在工具包根目录执行所有命令）。

## 首次部署（接收方按序执行，一次性）

1. **解压工具包**到工作目录（内含 `app/`、`models/`、`requirements.txt`、`selfcheck.py`、
   `凭据模板.csv`、`抽凭任务模板.xlsx`、《使用前必读.txt》），安装依赖：
   ```bash
   pip install -r requirements.txt
   python -m playwright install chromium
   ```
2. **配置系统地址**（内网域名向系统管理员索取，二选一）：
   - 环境变量：`set KINGDEE_BASE_HOST=https://<内网系统域名>`（会话内）/
     `setx KINGDEE_BASE_HOST "<...>"`（持久，重开终端生效）；
   - 或把包内 `本地配置模板.ini` 复制为 `本地配置.ini` 填写 `[kingdee] base_host`
     （该文件含内网地址：勿提交 git、勿外传）。
3. **准备凭据**：向项目负责人取得**本人有权使用**的账号。推荐把 `凭据模板.csv`
   复制到仓库外安全目录填写后用 `--creds <路径>` 指定；或按《使用前必读》在
   `教程文件/` 下创建账号密码文件（A1=账号、A2=密码）。**凭据严禁入库、严禁写入
   日志/抓包/聊天记录。**
4. **VPN**：使用者提前登录内网 VPN（EasyConnect 类；地址同向管理员索取）。
5. **环境自检（推荐由向导代跑）**：`python setup_wizard.py --auto` 自动完成
   系统地址/凭据/OCR 管道决策并运行 selfcheck（退出码 0=就绪）；或手动：
   `python selfcheck.py` 7 项全 `[PASS]` 才继续（见下节），再跑
   `python -m app.cli check` 必须输出「自检通过」。
6. **样本校验**：请使用者提供 1~2 张**已知附件内容**的单据号跑小批量，
   人工比对附件数量与内容齐全后再上正式批量（同时校验账号权限范围）。

## 环境自检（selfcheck.py 的 7 项与失败处置）

| 检查项 | FAIL 时处置 |
|---|---|
| Python 版本（需 3.10+） | 安装/切换 Python |
| Python 依赖 | 按 FAIL 提示补装缺失模块（requirements.txt） |
| 随包 CPU OCR 权重 | `python -m app.ocr --download-models`（或向分发方要 models/onnx_v6） |
| CPU OCR 冒烟 | 看报错类型：缺依赖/缺权重按上两行处置；识别=否 时重跑一次 |
| 系统地址配置 | 按提示设 KINGDEE_BASE_HOST / KINGDEE_LOGIN_URL 或写 本地配置.ini |
| 凭据文件 | 按提示放凭据文件或 `--creds` 指定（见《使用前必读》第 3 节） |
| Playwright Chromium | `python -m playwright install chromium` |

结论必须是「环境可用 ✓」；出现 FAIL 修复后重跑，**不得带 FAIL 开始下载**。

GPU 口径：selfcheck 不验证 GPU；GPU 管道按「GPU 已配置（文件在位），首次 OCR 时验证，
失败自动回退 CPU」处理。本机有 GPU 环境时建议配置 gpu-medium
（速度参考值：GPU medium 0.52s/页 vs bundled CPU small 1.23s/页）。

## 前置条件（每次运行前确认）

1. selfcheck / check 已通过（本次会话内）。
2. VPN 在线（掉线时 `check` 会明确提示；隧道恢复后重跑即可）。
3. 凭据文件在位；**绝不读取/输出/复制密码内容**。
4. **账号单点**：运行期间不要让使用者在其他浏览器/网页端登录同一账号（会互踢）；
   被挤出时工具会自动重登一次并重跑该凭证；长批次可加 `--keep-alive 30`。
5. 输入文件：Sheet1 组织范围/包含下级，Sheet2 有 `公司`、`凭证编号`（13~14 位数字）。

## 命令

```bash
# 环境自检（网络/凭据/浏览器）—— 出问题先跑这个
python -m app.cli check

# 环境向导（首次部署推荐入口）：四步 系统地址→凭据→OCR 管道决策→自动 selfcheck，退出码 0=就绪
python setup_wizard.py [--auto] [--host <URL>] [--creds <PATH>] [--gpu-python <python.exe>] [--gpu-models <目录>] [--skip-creds]

# 生成空白输入模板（抽凭任务模板.xlsx）
python -m app.cli template

# 离线预检输入（不启动浏览器/VPN）：行数、唯一凭证、重复行、异常凭证号
python -m app.cli validate <任务.xlsx>

# 执行下载任务
python -m app.cli download <任务.xlsx> [输出目录] [--naming voucher|docno] [--workers 2] [--approval] [--keep-alive 30] [--creds <凭据.csv>]
# 不传 --naming 默认 docno（回单号，OCR 失败回退凭证号）；发票始终 发票NO.发票号

# 收入合同检查及真实性测试
python -m app.cli contract-template [输出路径]
python -m app.cli contract-check <任务.xlsx> [--out output] [--ocr auto|gpu|cpu] [--manual 人工判断.json] [--no-pages]

# 归档影像核对/补件、主批次∪复跑合并
python -m app.cli archive-check <批次目录> [--voucher <凭证号>] [--download-missing] [--dry-run]
python -m app.cli merge <主批次目录> <复跑目录>
python -m app.cli review <批次目录> [--status 部分下载] [--voucher 号,号] [--company 关键词]
# v0.0.2 起包含 merge/archive-check；review 人工复核多标签页见《使用前必读》7a
```

> 详细操作规程（预检→执行→验收→失败处置→安全红线）见同目录 [`README.md`](README.md)。

## 输入模板格式

- **Sheet1「任务参数」**：核算组织范围（板块名或公司名，逗号分隔可多个）、是否包含
  下级（是/否）、记账日期起/止（默认当年全年）、是否下载审批流（是/否，默认否）、
  下载后联动收入合同检查（是/否，默认否；是=下载完自动对本批次做合同检查，
  需另填联动合同文件/文件夹路径；顺序执行，不支持边下边查）。
- **Sheet2「抽凭清单」**：**A 列「所属科目和审计程序」**（决定输出分类目录）+
  `公司`、`凭证编号`（必填，C 列 13~14 位数字，已预置文本格式，表头红色突出）；
  D 列「总账日期」（选填）、E 列「发生额」（选填）、F 列「说明」（选填，兼作凭证说明）。
  下载键是「公司+凭证编号」。
- 旧模板的 42 列序时账仍兼容读取；缺 A 列时统一归入 `<公司>/凭证抽查/<凭证号>/`；
  旧「所属测试」列自动映射新列名并在 validate/日志提示。
- D～F 列随下载写入 `凭证头数据.json`（`source=template`）；无 sidecar 的旧批次，
  合同检查回退读批次内 `任务模板.xlsx`，不需要重连 VPN 重下。
- 数值化痕迹（`123...0`）自动还原；非 13~14 位凭证号在 validate/运行日志告警。
- **任务完成后默认不复位输入模板**；需清空时显式 `--reset-template`。
  输出目录的 `任务模板.xlsx` 始终保留本批原始数据。

## 输出物

```
<输出目录>/                # 只保留这些
  任务模板.xlsx           # 任务输入模板副本
  <公司>/<所属科目和审计程序>/<凭证号>/<文件>
  输出产物清单.xlsx       # 凭证状态 + 附件清单（每凭证一行，内容「、」合并）
  凭证头数据.json         # 凭证头 sidecar（bookeddate/期间/摘要/金额），供合同检查复用
```

- 不生成公司 zip；日志外置 `output/_logs/<批次名>/_progress.log`（并发分片合并后删除）。
- 清单被 Excel 占用时兜底另存 `输出产物清单_最新.xlsx`。

文件命名：
- **发票（固定）**：`发票NO.<发票号>.ofd/.pdf`，不受 `--naming` 影响；号源缺失回退
  `<凭证号> 发票<i>` 并备注。
- `voucher`（默认，仅回单）：`<凭证号> 回单N`；源单 `<凭证号>-<序号> <源单类型>-<原文件名>`。
- `--naming docno`（仅回单）：`回单NO.<回单号>`；一个文件多张回单不拆分，
  命名 `回单NO.<号1>、NO.<号2>…`（优先「回单编号」，其次「交易流水号」）。
- 旧别名 `phase1/phase2` 仍可用，提示后映射。
- 审批流（可选）：`<凭证号> 审批流1.png/.json`，不计入标准附件数。

## 运行时行为（agent 需知）

- 无头 Chromium；主路径=**纯 API**（UI 仅每任务一次用于打开列表/设组织）。
  单凭证约 **18~36 秒**（含审批流；服务端有波动）；多凭证轮询
  `output/_logs/<批次>/_progress.log`；`--workers 2` 并发（每 worker 独立 profile，
  父进程合并产物清单）。每 worker 固定 ~43s 登录/组织准备，凭证少（<5）并发不划算。
- **下载状态五态**：`已下载` / `部分下载，待人工复核` / `有凭证，无附件` / `无凭证` /
  `失败`。**"有凭证无附件"是正常业务结论**（系统明确提示无附件），不要当失败重试；
  "部分下载/失败"必须把备注原文如实交付，不要自行改状态。
- 每凭证结束打印凭证级对账（源单+回单 vs 卡片基准）：**少于**基准=P0 预警需人工复核；
  多于基准=计数口径差异放行并备注。发票与源单分开对账，发票缺口不并入源单计数。
- 记账日期：API 搜索按凭证号年份选日期码/整年区间；未命中依次尝试「年份~当前年宽区间」
  「无日期过滤」。凭证号内含 yyyyMM（3 位组织码+6 位年月+4~5 位序号）。
- 发票三链路并存（rim/sim 新版/收票单 AVT），工具自动分流；**查看器判空 ≠ 无发票**。
- 源单直链偶发返回 JSON（文件服务瞬时异常）→ 自动等 2s 重拉一次，仍失败标失败并带
  返回片段。会话被挤出 → 自动清 Cookie 重登一次重跑该凭证。
- 重复文件按内容 MD5 去重；共享上游单据有跨 worker 缓存（同批大文件只拉一次）。
- 凭证本身无回单时，自动尝试从其**关联凭证**取回单（兜底；取到即正常交付，对账口径不变）。

## 收入合同检查及真实性测试（可选能力）

对**已下载批次**的凭证附件 + 指定合同做 OCR 取数，填列「收入合同检查模板」。
输入模板 3 个 sheet（从这里开始/任务参数/合同清单/抽凭清单/使用说明），
唯一必填 sheet 是「任务参数」（合同路径、凭证附件根目录、可选下载任务文件）。
核心铁律：**未记载事项诚实留空**；每个事实字段必须「文件+页码+原文引文」且回验逐字命中；
职业判断字段只出草稿或留待人工。输出：合同/凭证原文 md、检查底稿、取数溯源、未记载事项。

- **客户核验（天眼查）为可选增强**：仅在有该 MCP 工具的 agent 环境可用
  （search_companies → get_company_basic_profile → get_risk_overview）；
  其他环境**自动降级**（G 列保持"留待人工判断"+生成核验工作单），不报错。
  只向天眼查发送客户名称；交易金额不出本地。
- 水印清洗：OCR 文本中每页重复的短 token 判为水印，从抽取输入剔除（原始 md/页面图保留）。

## 常见故障排查

| 现象 | 处置 |
|---|---|
| check 报无法访问系统 | VPN 未登录，请使用者先登录；隧道恢复后重跑 |
| selfcheck 系统地址 FAIL | 配置 KINGDEE_BASE_HOST / 本地配置.ini（见首次部署第 2 步） |
| 登录卡在登录页 | 账号在别处登录被踢；关闭其他会话重跑 |
| 大量"打开失败/搜索未生效" | 系统繁忙（服务端慢），等 5 分钟重跑；引擎已内置重试 |
| 某源单"下载失败" | 备注列有原因；单独重跑该凭证（已下载文件不重复下载） |
| "有凭证，无附件" | 正常业务结论 |
| 并发 worker 卡死大文件 | 新版已带停滞熔断+共享缓存；仍复现请把日志交付维护者 |

## 架构与关键实现（改代码前必读）

协议/接口内部文档不随分发版提供（需要时向分发方索取）。改代码前的核心要点：

- **主路径纯 API**（`app/task.py::_process_one_api`）。唯一关键坑：所有 loadData 必须带
  动作信封 `[{key:"",methodName:"loadData",args:[],postData:[]}]`，`params=[]` 会报
  `Index: 0, Size: 0`（不是权限问题）。
- 每批默认 fresh_session 清 Cookie 新登录（服务端保留已开卡片，重复开卡只回 activate）。
- 苍穹页面存在同名不可见节点 → 按文本点击必须过滤可见元素；按钮 handler 绑在叶子节点
  → JS 派发优先叶子。
- 发票按 `viewinvoice` showForm 的 appId 分流：rim（真文件在 download_all_file 的 zip 内，
  downloadUrl 只是封面）/ sim 新版（纯 API 取 PDF）/ gl 容器+AVT（发票在源单层
  `invoiceno/originalgraphurl`，走 attachment/download.do）。
- 回单：`showelecreceipt` 必须在 `selectTab(relationtab)` 之前调用。
- OCR：`app/ocr.py` GPU（GEG_OCR_GPU_PYTHON/GPU_MODELS 或 本地配置.ini [ocr]）→
  bundled small（随包）→ external → builtin 四级回退；文本层 PDF 不跑 OCR；
  识别失败回退 voucher 命名不阻断下载。`python -m app.ocr --info` 查看级别。
- GPU OCR 初始化失败：日志显示回退 CPU；检查 NVIDIA 驱动与 GPU 环境配置
  （GEG_OCR_GPU_* / 本地配置.ini [ocr]）。
