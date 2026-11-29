# OfficeAgent —— Win7 优先的办公 AI Agent

面向会计/打工人高频办公任务的 AI Agent（不是聊天框：会自己调工具把活干完，并把产物文件直接交给你）。
目标环境 **Windows 7 SP1 x64**（含 Server 2008 R2 SP1；无外网可离线补全）。

> 当前版本 **0.9.16**（`host\src\MainForm.cs` 与 `installer\officeagent.iss` 为权威版本号）。设计方案见 `..\OfficeAgent-设计方案.md`；上手说明见 [新手手册.md](新手手册.md)；给下一个开发 agent 的接手计划见 [下一步优化提示词.md](下一步优化提示词.md)；安全审计报告见 [SECURITY-AUDIT.md](SECURITY-AUDIT.md)。
>
> 近期变化：
> - **0.9.16**：安全整改五项 P2——LLM 端点与下载地址默认拒绝 http 明文（仅「允许内网端点」+私网/回环放行，见 host\src\HostGuard.cs 的 CheckPlainHttp）；download_file 新增可选 sha256 校验，可执行/脚本类落盘一律改存 .download 后缀（host\src\DownloadSafety.cs）；ProgramData 暂存副本在执行前复检哈希（boot\src\Installer.cs 的 RecheckStage）；自管目录里的 config.json / memory.json / audit*.jsonl 删除改为需确认（host\src\SafetyGuard.cs）；delete_file 改走回收站，临时目录除外（host\src\RecycleBin.cs）。签名仍未做，见 SECURITY-AUDIT.md P1-3 / P3-3。
> - **0.9.15**：安全整改三项 P1——解压类离线组件（python / LibreOffice / wheels）解压前补 SHA256 校验（`boot\src\PayloadHashes.cs`）；`/agenttest` 等自测入口只跳确认、不再跳过系统关键目录的硬拒绝；提权引导器 `OfficeAgentBootAdmin.exe` 增加哈希自证，与随包常量不符即拒绝提权（`core\src\AdminVerify.cs`，清单由 `boot\build.ps1` 编进二进制）。签名仍未做，见 `SECURITY-AUDIT.md` P1-3 / P3-3。
> - **0.9.14**：CLI 控制台接线收敛（真 console / 重定向双路均 UTF-8）；E2E 把会话库/记忆/历史与 config 一并备份还原，不再污染真实会话。
> - **0.9.x**：技能体系（`skills\*` 清单 + SkillToolBridge 工具投影 + 成功率台账 + 失败换路）；API 密钥按服务商主机分槽 DPAPI 存储、多账号 `模型名#tag` 槽位；伪工具调用（代码块假 function call）识别；frp 打印模板解析与考勤分析；姓名脱敏（模型侧以「员工NN」代称、显示时还原真名）。
> - **0.8.2**：安全兜底——C 盘文件写/删、删除表格强制弹窗确认（可"始终允许此目录"，盘根除外）；新增受守卫的 `delete_file` 工具；工作区支持选磁盘；安装向导中文化。
> - **0.8.1**：Excel 弹窗两根因修复（孤儿 styles 部件=「部分内容有问题」、独占读=「文件正在使用」）；模板打开即落在可用表；流水首页汇总速览；预览页「打开源文件所在地」。
> - **0.8.0**：**带公式工作簿生成**（工资表/增值税台账/流水账三模板 + 自由定制，填数即自动算、改明细汇总联动）+ 内置 Excel 公式大全查询 + 表达不清必须反问的铁律。
> - **0.6.3**：agent 多轮效率（先定位→一次做对、重复调用拦截、轮次 10→12）；最终答复流式；工具失败给「为什么+怎么办」；产物同名自动改名不覆盖。


## 它能做什么

**对话即任务**：说“核对这两个表”“把这些表汇总成底稿”“建一个 3 页 AI 发展 PPT”，agent 会自己列目录、读文件、调工具，完成后把生成的 xlsx/pptx 以**文件卡片**交给你（点击即可预览）。

| 能力 | 说明 |
| ---------------------------------- | ------------------------------------------ |
| 会话式 agent | 工具循环（读文本/PDF、列目录、下载、转换、建表、**建带公式工作簿**、**删文件（受确认守卫）**、建 PPT、环境修复）；多轮上下文；可选联网搜索 |
| 带公式表格 | 三模板（工资表套账 / 增值税台账 / 流水账）+ 按口述自由定制；预置空白公式行，填数即算；改明细汇总自动联动；内置 95 条会计向公式离线查询 |
| 两表核对 | 归一化键匹配 + FIFO 配对 + 金额容差；差异表带双侧单元格引用；Verifier 勾稽自证 |
| 多簿汇总 | 按表头名归集（列序无关）→ 合并底稿（SUM 公式）+ 逐文件勾稽校验页 |
| 发票提取 | pdfium 文本层直提（号码/日期/税号/金额/税额/价税合计）；单票勾稽；扫描件进未识别清单 |
| 文档转换 | xlsx/csv/pdf/doc/ppt 互转；frp 打印模板解析→xlsx（查看/输出）：原生直写 → LibreOffice → Office COM（Excel→PDF 有挂死看门狗） |
| 隐私分级 | L0 全本地 / **L1 脱敏出网（默认）** / L2 全量；手机号/身份证/银行卡/税号/邮箱规则脱敏 |
| 审计哈希链 | SHA256 链式 JSONL，删改可检出；文件读写/LLM 调用/动作全记录 |
| 工作区（项目） | 侧边栏按项目分组，每个项目挂自己的文件夹；产物/@ 引用/下载默认落到当前项目；工作区可选磁盘 |
| 安全兜底 | C 盘文件写入/删除、删除表格 → 强制弹窗确认（可"始终允许此目录"，盘根不提供）；临时目录与应用自管路径豁免 |
| 会话管理 | 归档 / 恢复 / 删除；输入 `@` 引用工作区文件 |
| 离线补全 | 引导器自检 KB/.NET/VC++/LibreOffice/wheels 并离线补全，**组件齐全时直接启动不弹窗** |

## 目录

```
core/      共享层：Detect.cs（环境检测）+ ProcRunner.cs（进程启动唯一出口）+ JobObject/MiniZip
boot/      .NET 3.5 引导器：检测 → 离线补全 → 复检 → 启动主程序（/report-only /fix /adminfix /ui /console）
host/      .NET 4.8 主程序（同源码可编 3.5 降级壳 OfficeAgent35.exe）
             文档引擎：MiniXlsx / MiniCsv / MiniXlsxWrite / ConvertEngine / Pdfium / PdfTextReader / PptWriter
             agent：AgentLoop（工具循环+收尾跳）/ AgentTools（工具白名单）/ LlmClient
             场景：ReconEngine / MergeEngine / InvoiceEngine
             骨架：MaskEngine / AuditLog / HostGuard / SessionStore / WorkspaceStore / CaretHelper
             安全兜底：SafetyGuard（三态判定）/ SafetyConfirm（确认桥）/ ConfirmDialog（弹窗）
             UI：MainForm(+partial Recon)、ChatPanel、SetupDialog
installer/ officeagent.iss（Inno 双 SKU：/DSKU=complete 全离线 或 lite 在线补全；per-user 免管理员安装）
bin/       pdfium.dll（Chromium 109.0.5406，Win7 可用）
store/     components.ini（组件↔官方源↔SHA256 权威清单）+ wheels 缓存（技能依赖，双架构）
payload/   离线组件仓（KB/.NET4.8/VCRT/Python/LO，大文件不入库，由 tools/download-payload.ps1 重建）
skills/    python38 技能（acct-tools / bank-recon / docx-report / row-stat / xlsx-ops，main.py 纯标准库）
templates/ make-ppt 模板等内置资源
tools/     构建与验证脚本（payload 下载/校验、fixture 生成、VM 辅助）
tests/     e2e\e2e.ps1（35 用例）+ fixtures + WIN7-VM-验收.md
```

## 运行方式与权限

- 安装：Inno per-user（`PrivilegesRequired=lowest`），默认装到 `%LOCALAPPDATA%\OfficeAgent`，装完图标指向 `boot\OfficeAgentBoot.exe`。
- 日常启动：引导器（.NET 3.5，Win7 零前置）自检环境，组件齐全直接启动主程序 `host\OfficeAgent.exe`（无 4.8 时启降级壳 `OfficeAgent35.exe`）；缺失项只在**集合变化时**提醒一次（BootGate）。
- 管理员权限：仅在用户主动点「安装缺失组件」且缺失项需要系统级安装（KB/.NET/VC++）时，启动 `boot\OfficeAgentBootAdmin.exe`（requireAdministrator 清单）弹 UAC；拒绝 UAC 则跳过系统组件继续。agent 工具 `repair_environment` 同理走 RepairLauncher。
- CLI：`build\host\OfficeAgent.exe` 支持 `/recon /merge /invoices /convert /pdftext` 等场景参数与 `/safetytest` 等自测参数（见下节）。注意 `/agenttest` 为真模型自测入口、**会跳过安全确认（Confirm）环节**——模型可无人值守地写系统盘，但系统关键目录（Windows / Program Files / ProgramData）的硬拒绝仍然生效。不要用于真实任务（见 SECURITY-AUDIT.md P1-1）。

## 构建与自测

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File build-all.ps1        # boot(net35) + host(net4x, 双目标)

# 无头自测（全部返回 0 为通过）
build\host\OfficeAgent.exe /guardtest          # 出网守卫
build\host\OfficeAgent.exe /masktest           # 脱敏引擎
build\host\OfficeAgent.exe /intents            # 意图路由
build\host\OfficeAgent.exe /suggesttest        # 列映射建议
build\host\OfficeAgent.exe /skilltest          # 技能体系
build\host\OfficeAgent.exe /carettest          # 输入框光标定位回归
build\host\OfficeAgent.exe /gridtest <xlsx>    # 表格读取（表头/行序）回归
build\host\OfficeAgent.exe /bridgetest         # 技能→工具投影（规划层一期）
build\host\OfficeAgent.exe /plantest          # 编排：预算/产物/换路/三期
build\host\OfficeAgent.exe /perftest          # 低配优化：预览有界性 + 流式解压一致性
build\host\OfficeAgent.exe /toolidtest        # tool_call_id 解析/归一化（并行工具调用不串号）
build\host\OfficeAgent.exe /formulatest       # 带公式工作簿：公式落位/页序/页内速览/括号配平
build\host\OfficeAgent.exe /urltest           # 服务地址诊断：裸域名补 /v1、多账号密钥槽（#tag）
build\host\OfficeAgent.exe /frptest           # .frp 打印模板解析 + 考勤分析（跨零点工时/无打卡日）
build\host\OfficeAgent.exe /safetytest        # 安全兜底：C盘/删表确认、delete_file、豁免目录
build\host\OfficeAgent.exe /audittest         # 审计哈希链校验
build\host\OfficeAgent.exe /droptest          # 拖放链路回归：AllowDrop 接线、引用条置顶与显隐
build\host\OfficeAgent.exe /agenttest "读一下 D:\a.txt"     # 真模型 agent 循环

# 场景 CLI
build\host\OfficeAgent.exe /recon <A> <B> --keya 账号 --keyb 对方账号 --debita 收入 --credita 支出 --debitb 借方 --creditb 贷方 --tol 0.01
build\host\OfficeAgent.exe /merge <files...> --targets "科目,金额" --srcs "科目,金额" --amounts "金额"
build\host\OfficeAgent.exe /invoices <pdf...> --out 发票清单.xlsx
build\host\OfficeAgent.exe /convert <file> <pdf|csv|xlsx>
build\host\OfficeAgent.exe /pdftext <in.pdf>

# E2E（CLI 冒烟 + UI 全流程；会覆盖本机 config，注意备份）
powershell -NoProfile -STA -ExecutionPolicy Bypass -File tests\e2e\e2e.ps1

# 带公式工作簿实算复验：/formulatest 生成 → LibreOffice 无头重算 → python tools\verify-recalc.py
# （LO 转换命令与期望值见 交接-0.8.1.md §3.3；LO 在仓库外 D:\ai\工作\OfficeAgent-deps-lo76\）

# 出安装包
"C:\Program Files (x86)\Inno Setup 6\ISCC.exe" /DSKU=lite installer\officeagent.iss
"C:\Program Files (x86)\Inno Setup 6\ISCC.exe" /DSKU=complete installer\officeagent.iss
```

## 注意事项

- 全部 exe **未签名**（`installer\officeagent.iss` 注释已备注：发布前需 Authenticode 签名），首次运行会有 SmartScreen/AV 提示；UAC 弹窗显示"未知发布者"属预期。
- `/agenttest`、`/selftest` 等自测入口会显式置 `SafetyConfirm.AllowAllForTest`，它**只跳过 Confirm**（无人值守不弹窗），系统关键目录的 Deny 不会被跳过。仍仅限开发自检，勿用于真实文件。
- `tests\e2e\e2e.ps1` 运行时会备份并还原本机 `config.json` / 会话库 / 记忆 / 历史（`.e2e-backup`），异常中断后的残留备份会在下次运行时自动还原。
- 用户数据位置：配置与审计在 `%LOCALAPPDATA%\OfficeAgent\`（`config.json` 密钥为 DPAPI 密文、`audit.jsonl` 为 SHA256 哈希链审计日志、引导日志 `logs\`）；产物统一落「下载\表格」。
- payload 大文件不入 git（`.gitignore` 已排除），断网机随包分发即可，有网机用 `tools\download-payload.ps1` 重建后必须跑 `tools\verify-payload.ps1` 校验。

## 工程红线（评审必查）

1. 子进程只经 `ProcRunner` / 白名单形态启动：编译期常量路径 + 字面量参数，禁 shell 拼接。
2. 源码与构建脚本同守 **C# 3.0** 语法（无 LINQ/HashSet）；`build*.ps1` 纯 ASCII，含中文的 `.ps1` 必须带 UTF-8 BOM。
3. 安装器先 SHA256 校验 → 复制到固定暂存路径 → 再执行；清单/网络数据不参与命令行构造。
4. API Key 仅经 **DPAPI** 落盘，支持环境变量覆盖；源码/测试不含任何凭据字面量。
5. 输出一律 UTF-8；子进程 stdio 显式 UTF-8。

## Win7 兼容覆盖

| 目标环境 | 状态 | 说明 |
| -------------------------- | ------- | ---------------------------------------- |
| Win7 SP1 x64 | ✅ 主目标 | 引导器 AnyCPU（x64 原生跑，wusa 不被 WOW64 重定向） |
| Server 2008 R2 SP1 | ✅ 同内核 | 检测项显式识别（SM_SERVERR2） |
| Win7 SP1 x86 | ⚠️ 降级可用 | KB x86 变体已就位，引导器按位宽自动选 |
| Win7 RTM（无 SP1） | ⚠️ 阻塞 | .NET 4.8 硬性要求 SP1，引导页明示不假装可装 |
| 无管理员 | ✅ | per-user 安装；系统组件需提权一次，拒绝则走 3.5 降级壳 |
| 无外网 | ✅ | payload 离线补全，SHA256 锁定 |


## x64 专项修复（细节留档）

- **wusa 启动**：x86 引导进程在 x64 上 `System32\wusa.exe` 会被 WOW64 重定向到不存在的 `SysWOW64\wusa.exe` → 引导器改 AnyCPU（x64 原生跑），32 位系统仍 32 位运行。
- **VC++ x64 误检**：`GetSystemWow64Directory` 返回的是 SysWOW64（非原生 System32），旧逻辑把 x86 运行库当成 x64 → 新增 `EnvDetect.DirOfBitness(bool)`，32/64 位进程下都取语义正确的目录（32 位进程经 Sysnative 探测 x64 库）。
- **LibreOffice 只查 x86 目录**：32 位进程的 `ProgramFiles` 指向 `(x86)` → 探测候选补 `ProgramW6432` 与 `ProgramFiles(x86)`，x64 版 LO 安装可被发现（Detect + ConvertEngine.FindSoffice 双处）。
- **.NET 4.8 注册表缺失回退**：精简镜像 Release 值缺失时，用 `Framework64\v4.0.30319\clr.dll` 文件版本 ≥ 4.0.30319.42000 回退判定（该目录不经 WOW64 重定向）。
