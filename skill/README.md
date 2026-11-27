# kingdee-voucher-download：部署指南 + AI 操作手册

本文件夹是一个可直接安装的 **agent skill**（技能）：
让 AI/自动化助手代替使用者，为金蝶云苍穹财务共享中心批量下载凭证附件（发票/回单/源单），
并可对已下载批次做收入合同检查及真实性测试。

**本 skill 只含操作规程，不含工具代码与任何凭据/内网地址。**
工具代码在配套的**工具包 zip**（分发方提供：含 `app/`、`models/`、`selfcheck.py`、
`requirements.txt`、`凭据模板.csv`、《使用前必读.txt》等）。

---

## Part A 部署指南（使用者 / 接收方 agent）

### A1 安装 skill

- **ZCode**：把本文件夹整体复制到用户技能目录 `~/.zcode/skills/kingdee-voucher-download/`
  （Windows 即 `C:\Users\<你>\.zcode\skills\`），重启会话后即可被识别。
- **其他 agent 框架**：把本文件夹放到你的技能目录（保持 SKILL.md+README.md 同级）；
  或直接在会话中把 [`SKILL.md`](SKILL.md) 作为操作规程读取执行。

### A2 准备工具包（一次性）

1. 解压工具包 zip 到工作目录（下文所有命令在**工具包根目录**执行）。
2. 安装依赖：
   ```bash
   pip install -r requirements.txt
   python -m playwright install chromium
   ```
3. **配置系统地址**（内网域名向系统管理员索取）：
   ```bash
   set KINGDEE_BASE_HOST=https://<内网系统域名>          # 会话内
   setx KINGDEE_BASE_HOST "<内网系统域名>"               # 持久（重开终端生效）
   ```
   或把包内 `本地配置模板.ini` 复制为 `本地配置.ini` 填 `[kingdee] base_host`。
   **本地配置.ini 含内网地址：勿提交 git、勿外传。**
4. **凭据**（二选一，详见包内《使用前必读》第 3 节）：
   - 推荐：把 `凭据模板.csv` 复制到仓库外安全目录填写，运行时 `--creds <路径>`；
   - 或在包内 `教程文件/` 下创建账号密码文件（A1=账号、A2=密码，同构 CSV 亦可）。
   **不要使用他人账号；不要把账号密码写进脚本、日志、文档或聊天记录。**
5. **VPN**：使用者提前登录内网 VPN（EasyConnect 类，地址同向管理员索取）。

### A2+ 环境向导（推荐入口）

工具包根目录的 `setup_wizard.py` 把「系统地址 → 凭据 → OCR 管道决策 → 自动 selfcheck」
四步串成一条命令（退出码 **0 = 环境就绪**）：

```bash
python setup_wizard.py            # 交互式（新手推荐）
python setup_wizard.py --auto     # 无人值守（agent 部署用）
```

可选参数：`--host <URL>`（系统地址）、`--creds <PATH>`（凭据文件）、
`--gpu-python <python.exe>` / `--gpu-models <目录>`（GPU 管道）、`--skip-creds`（跳过凭据步骤）。

- **GPU 建议**：本机有 GPU 环境时在 OCR 决策步选 gpu-medium 管道——
  GPU 已配置（文件在位），首次 OCR 时验证，失败自动回退 CPU；
  速度参考值：GPU medium 预热后 0.52s/页，bundled CPU small 1.23s/页。
- 向导最后一步自动运行 selfcheck，跑通即等价完成 A3 的 `python selfcheck.py`；
  不用向导也可按 A2/A3 手动配置。

### A3 环境自检（每次正式运行前）

```bash
python selfcheck.py            # 7 项全 [PASS]、结论「环境可用 ✓」才可开始
python -m app.cli check        # 网络/凭据/浏览器，「自检通过」才可开始
```

selfcheck 任何 FAIL 的处置见 SKILL.md「环境自检」表。未配置系统地址或凭据时
会被明确拦截并给出配置指引——这是预期行为。

### A4 首次样本校验（一次性）

请使用者提供 1~2 张**已知附件内容**的单据号：`template` 生成模板 → 填入 →
`validate` → `download` 小批量 → 人工比对附件数量与内容。通过后再上正式批量。

---

## Part B AI 操作手册（接手本 skill 的 AI/自动化助手按此执行）

读取使用者预填的 Excel → 预检 → 登录金蝶云苍穹（VPN 已由使用者登录）→
纯 API 下载发票/回单/源单附件 → 多级对账 → 输出任务模板 + 三层附件目录 + 产物清单 Excel。
把「失败/需复核」项如实交付，**不要自行判定无遗漏**。

### B1 开始前必须确认

0. **环境自查**：`python selfcheck.py` 全 `[PASS]` 才继续（CPU OCR 冒烟用随包权重，无需 GPU）。
1. **授权**：使用者已确认这是内部审计用途，并拥有目标数据权限。
2. **VPN**：已连接内网 VPN；`python -m app.cli check` 输出「自检通过 ✓」才继续。
3. **凭据**：默认 `教程文件/账号密码.xls`，或使用者用 `--creds <路径>` 指定。
   绝不读取/输出/复制密码内容；绝不把凭据文件、`net_log*.jsonl`、`output/`
   提交到仓库或发到外部。
4. **账号单点**：运行期间不要让使用者在其他浏览器/网页端登录同一账号（会互踢）；
   长批次可加 `--keep-alive 30`；被挤出时工具自动重登一次。
5. **输入文件**：Sheet1 组织范围/包含下级，Sheet2 有 `公司`、`凭证编号`（13~14 位数字）。

### B2 标准操作流程

#### 步骤 1：生成/确认模板

```bash
python -m app.cli template            # 生成 抽凭任务模板.xlsx
```

- Sheet1「任务参数」：核算组织范围、是否包含下级、记账日期起/止（默认当年全年）、
  是否下载审批流（默认否）、下载后联动收入合同检查（默认否；是=下载完自动对本批次
  做合同检查，需另填联动合同文件/文件夹路径）；
- Sheet2「抽凭清单」：**A 列「所属科目和审计程序」**（决定输出分类目录）+ `公司`、
  `凭证编号`（必填，C 列 13~14 位数字，表头红色突出）；D「总账日期」（选填）、
  E「发生额」（选填）、F「说明」（选填，兼作凭证说明）；每行一张凭证；
- 所有列已预置文本格式，**不要让使用者改成数值格式**；
- 旧模板的 42 列序时账仍兼容读取；缺 A 列时归入 `凭证抽查`；
- D～F 列随产物写入 `凭证头数据.json`；合同检查无 sidecar 时回退读批次内
  `任务模板.xlsx`，**不需要重新下载**；
- 任务完成后**默认不复位**输入模板；需要清空时显式 `--reset-template`。

#### 步骤 2：离线预检（不连 VPN）

```bash
python -m app.cli validate <任务.xlsx>
```

必须向使用者报告：行数、唯一凭证数、待下载任务数、公司数；重复行、同凭证多测试
（会合并下载一次）；异常凭证号（`.0`/前导零/非 13~14 位）；同凭证多公司、缺列、
总账日期超出区间、凭证号年份错配。**有异常先让使用者核对，不要直接开跑。**

#### 步骤 3：执行

```bash
# 默认：发票NO.发票号；回单按回单号（OCR）
python -m app.cli download <任务.xlsx> output/<批次名>

# 回单按真实回单号（推荐审计交付）
python -m app.cli download <任务.xlsx> output/<批次名> --naming docno

# 需要审批流（Sheet1=是 亦可；命令行优先）
python -m app.cli download <任务.xlsx> output/<批次名> --naming docno --approval

# 20+ 张：并发
python -m app.cli download <任务.xlsx> output/<批次名> --workers 3 --naming docno

# 长批次保活（每 30 秒）
python -m app.cli download <任务.xlsx> output/<批次名> --keep-alive 30

# 凭据不在默认位置
python -m app.cli download <任务.xlsx> output/<批次名> --creds <路径>
```

参数选择规则：
- 发票始终 `发票NO.<发票号>` 命名，不受 `--naming` 影响；
- 使用者要「回单号命名」→ `--naming docno`；旧别名 `phase1/phase2` 自动映射；
- 审批流 → Sheet1=是 或 `--approval`（额外 PNG/JSON，不计入标准附件数）；
- 20 张以上 → `--workers 2` 或 `3`；2 张以内并发收益不大（每 worker 固定 ~43s 登录成本）；
- 长批次或服务端空闲校验较严 → `--keep-alive 30`；运行期间禁止手工登录同账号；
- `--ui-fallback` 仅在 API 失败且使用者接受回单 voucher/无审批时使用；更推荐重跑 API。

#### 步骤 4：验收与汇报

验收依据 = 首次部署时使用者提供的「已知附件内容」样本清单 + 本批
`输出产物清单.xlsx`（状态/附件数/附件内容逐条比对）。

汇报必须包含：输出目录绝对路径；每张凭证状态与附件数；**所有「失败/部分下载」行的
备注原文**并建议处置；对账结果（源单+回单 vs 卡片基准；多于基准时备注口径差异）。
**禁止把 `失败` 说成 `已下载`，禁止在没有对账结果时宣称「附件齐全」。**

### B3 输出结构

```
<输出目录>/                # 只保留这些
  任务模板.xlsx           # 任务输入模板副本
  <公司>/<所属科目和审计程序>/<凭证号>/<附件>
  输出产物清单.xlsx       # 凭证状态 + 附件清单（每凭证一行，附件内容「、」合并）
  凭证头数据.json         # 凭证头 sidecar（bookeddate/期间/摘要/金额）
```

- 清单被 Excel 占用时兜底另存 `输出产物清单_最新.xlsx`（提醒使用者关闭 Excel）；
- 日志在批次外 `output/_logs/<批次>/`；
- 状态：`已下载` / `部分下载，待人工复核` / `有凭证，无附件` / `无凭证` / `失败`。

### B4 常见失败与处理

- 「发票查看器未返回 download 链接」：已自动重试，仍失败重跑该凭证；
- 「收票单有发票号但无版式文件」：AVT 有 `invoiceno`、`originalgraphurl` 为空，需人工补件；
- 「AVT 发票对账不平」：按备注重跑或人工核查；
- 「会话被挤出/超时」：工具已自动重登一次，仍失败请关闭其他会话后重跑，长批次加
  `--keep-alive 30`；
- 「查看发票」弹「长时间未操作」：gl 容器内嵌 rim 表单被服务端拒绝，不是账号真被登出；
  工具不点该内嵌路径，发票由收票单（AVT）取，出现提示会自动关闭；
- 「源单 loadData 报错」/「有节点无直链」：系统升级或权限问题，需人工核查；
- 「源单直链返回 JSON」：文件服务瞬时异常；已自动等 2 秒重拉一次，仍失败备注带
  返回内容片段，稍后重跑该凭证即可；
- 「凭证级对账不平: 源单附件N < 卡片基准M」：可能漏收，对照
  `output/_logs/<批次>/_progress.log` 核查；**只有"少于"才是失败**；
- 「卡片附件基准未取到」：不得判成功，必须人工复核；
- 回单 OCR 未识别：文件仍保存为 `凭证号 回单N`，产物清单备注注明；凭证本身无回单时，
  工具会自动从其**关联凭证**兜底取回单。
- 人工复核：`python -m app.cli review <批次目录> [--status 部分下载] [--voucher 号,号]`
  把待核查凭证开成同一浏览器的多标签页（有头保持打开，终端按回车收尾）；默认组织范围
  读批次任务模板 Sheet1，未填时取 本地配置.ini [template] default_org。

### B5 环境与 OCR

- 依赖：`pip install -r requirements.txt` + `python -m playwright install chromium`。
- 本地 OCR 优先级：
  1. `gpu-medium`（外部 GPU 环境，CUDA + PP-OCRv6 medium，常驻子进程；
     经 `GEG_OCR_GPU_PYTHON`/`GEG_OCR_GPU_MODELS` 或 本地配置.ini [ocr] 配置；
     GPU 已配置（文件在位），首次 OCR 时验证，失败自动回退 CPU）；
  2. `bundled`（工具包自带 `models/onnx_v6/` small，开箱即用）；
  3. `external`（外部模型目录或 `GEG_OCR_MODELS` 指定）；
  4. `builtin`（rapidocr 自带）。
- 查看当前级别：`python -m app.ocr --info`；
- 权重缺失：`python -m app.ocr --download-models`（`--force` 重下）；
- 强制 CPU：`set GEG_OCR_DEVICE=cpu`；
- 速度参考值（10043 回单实测）：GPU medium 预热后 0.52s/页，bundled CPU small 1.23s/页。

### B6 安全红线（不得违反）

1. 不读取、不打印、不复制、不提交账号密码；
2. 不把 `output/`、附件、底稿、`net_log*.jsonl` 发到外部或提交仓库；
3. 不绕过授权范围/组织范围去查询其他公司；
4. 输出目录保留本批任务副本；输入模板默认保留明细（`--reset-template` 可显式清空）；
5. 不在未跑 `check` 的情况下直接批量下载；
6. `本地配置.ini`（含内网地址）不提交、不外传。

### B7 相关文件

- 技能定义：[`SKILL.md`](SKILL.md)
- 包根说明：[`../README.md`](../README.md)；运行前必读：[`../使用前必读.txt`](../使用前必读.txt)
- 精简输入模板：[`../抽凭任务模板.xlsx`](../抽凭任务模板.xlsx)；凭据模板：[`../凭据模板.csv`](../凭据模板.csv)
- 系统地址模板：[`../本地配置模板.ini`](../本地配置模板.ini)
- 五步法参考：[`../resources/收入准则五步法_参考.md`](../resources/收入准则五步法_参考.md)
