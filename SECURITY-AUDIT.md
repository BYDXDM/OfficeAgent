# OfficeAgent 安全审计报告

- **审计对象**：`D:\ai\工作\OfficeAgent\`（仓库快照，审计时版本 0.9.14，见 `host\src\MainForm.cs:18` 与 `installer\officeagent.iss:9`；P1 三项修复于 0.9.15）
- **审计日期**：2026-11-07
- **审计方法**：静态代码审读（boot/core/host 全部 C# 源、Inno 安装脚本、tools/tests PowerShell/Python 脚本、store 组件清单）；payload 离线组件仓（约 1.6G 二进制）仅核对清单与哈希记录，不读内容；未联网、未运行任何仓库内代码。
- **结论速览**：P0 共 0 项；P1 共 3 项；P2 共 5 项；P3 共 6 项。整体安全设计水平较高（进程启动白名单、SHA256 锁定 payload、SafetyGuard 三态兜底、审计哈希链、DPAPI 密钥），主要缺口集中在**解压类组件未校验哈希**、**自测入口整体关闭安全层**、**未签名 + 提权链**三处。P1 三项已于 2026-11-29（0.9.15）修复，其中 P1-3 只落地哈希自证过渡，Authenticode 签名仍待办（见 P3-3）；P2 五项已于同日（0.9.16）全部修复。

## 一、系统定位与运行方式（审计背景）

面向 Win7 SP1 x64 的离线办公 AI Agent：说任务 → agent 调白名单工具（读文件/列目录/下载/转换/建表建 PPT/删文件/环境修复/技能）→ 产物落「下载\表格」。

- **入口**：Inno per-user 安装（`{localappdata}\OfficeAgent`，免管理员）→ 桌面图标启动 `boot\OfficeAgentBoot.exe`（.NET 3.5 引导器）；组件齐全直接拉起 `host\OfficeAgent.exe`（.NET 4.8）或降级壳 `OfficeAgent35.exe`。
- **提权点**：仅两处、同一形态——用户点「安装缺失组件」（BootForm）或 agent 调 `repair_environment` 工具时，启动 `boot\OfficeAgentBootAdmin.exe`（requireAdministrator 清单）弹 UAC；UAC 拒绝则跳过系统组件继续。日常运行全程不需要管理员。
- **出网点**：LLM 端点（用户配置）、`download_file` 工具、TLS 1.2 探针、payload 重建脚本（仅开发机）。

## 二、发现项汇总

| 级别 | 编号 | 位置 | 问题 |
|---|---|---|---|
| P0 | — | — | 无 |
| P1 | P1-1 | host\src\Program.cs:185-189, host\src\SafetyConfirm.cs:42 | `/agenttest` 等真模型入口整体关闭安全兜底，连系统目录 Deny 都被跳过 ✅ 已修复 |
| P1 | P1-2 | boot\src\Installer.cs:163-210 | python/LibreOffice/wheels 解压安装不走 SHA256 校验 ✅ 已修复 |
| P1 | P1-3 | installer\officeagent.iss:19-20, boot\src\BootLaunch.cs:69-86 | 提权 exe 位于 per-user 可写目录且未签名、无自证 ✅ 已修复（哈希自证过渡，签名待办） |
| P2 | P2-1 | host\src\AgentTools.cs:373, host\src\LlmClient.cs | http 明文未禁用，LLM 端点可配 http 致密钥明文传输 ✅ 已修复 |
| P2 | P2-2 | host\src\AgentTools.cs:367-457 | 下载文件无完整性校验、无危险类型警示 ✅ 已修复 |
| P2 | P2-3 | core\src\ProcRunner.cs:18-20, boot\src\Installer.cs:99-112 | ProgramData 暂存目录校验-复制-执行存在 TOCTOU ✅ 已修复 |
| P2 | P2-4 | host\src\SafetyGuard.cs:111-120 | 自管目录豁免使 config/audit 可被 agent 无确认删除 ✅ 已修复 |
| P2 | P2-5 | host\src\AgentTools.cs:689-726 | 非表格、非系统盘文件删除无确认且不可恢复 ✅ 已修复 |
| P3 | P3-1~6 | 见下文 | 白名单持久化、DNS rebinding、未签名、FindRoot、wheels 依赖、下载命名 |

## 三、P1（危险，应尽快修）

### P1-1 自测/agenttest 入口整体关闭安全兜底（含硬拒绝）

- **位置**：`host\src\Program.cs:185-189`（`/selftest /skilltest /planTest /bridgetest /formulatest /perftest /agenttest` 一律置 `SafetyConfirm.AllowAllForTest = true`）；`host\src\SafetyConfirm.cs:42`（`Ensure` 第一行 `if (AllowAllForTest) return true;` —— 在 `SafetyGuard.Classify` 之前，**连「系统关键目录」的 Deny 都被放行**）。
- **问题**：`/agenttest` 不是纯单测——它是接真模型、真工具、真文件系统的 agent 循环（README「构建与自测」一节有文档）。该开关下 `delete_file`、`download_file`、产物写入对**任何路径**（包括 `C:\Windows`）零确认零拒绝执行。
- **攻击/误操作场景**：用户按 README 用 `/agenttest "整理 D:\报表"` 跑真实任务；模型幻觉或被读入的文档内容提示注入 → `delete_file` 删掉任意文件、产物写到任意目录，无任何拦截；若从管理员终端启动则以管理员权限执行。
- **修复建议**：① 把「跳过」拆成两档：自测允许跳过 **Confirm**（无人值守），但 **Deny（系统关键目录）永不跳过**——把 `AllowAllForTest` 检查移到 `Classify` 之后、仅吞掉 Confirm 分支；② `/agenttest` 增加显式确认参数（如 `/agenttest --unsafe` 才放行）或在输出头部打印醒目警告；③ 将 README 中 `/agenttest` 标注为「危险：跳过安全兜底」。
- **修复记录（2026-11-29，0.9.15）**：按 ① 落地——`SafetyConfirm.Ensure` 里 `AllowAllForTest` 的检查从方法第一行移到 `Classify` 之后、`Deny` 分支之下，只吞 Confirm 分支，放行时记一条 `safety_test-allow` 审计；`Program.cs` 与 `SafetyConfirm.cs` 的注释同步改成「只跳 Confirm」；README 两处 `/agenttest` 警示改写为准确描述。③ 的措辞随之落地（不再说「整体关闭安全确认层」）。②（`--unsafe` 参数）未做：Deny 已无法被跳过，自测入口无人值守的价值高于再加一道开关。
- **回归用例**：`/safetytest` 新增两条——`AllowAllForTest 不跳过 Deny（系统关键目录仍拒绝）`、`AllowAllForTest 跳过 Confirm（系统盘写无人值守放行）`，实测 `safetytest ALL PASS`。

### P1-2 解压类离线组件不走 SHA256 校验（payload 投毒面）

- **位置**：`boot\src\Installer.cs:163-174`（`UnpackPy38` 仅 `File.Exists`）、`176-184`（`UnpackLo76` 仅查目录，且取 `Directory.GetFiles(dir,"*.zip")[0]`——**顺序不指定**）、`190-210`（`InstallWheels` 对 `store\wheels\*.whl` 全部直接解压）。对照：`store\components.ini` 里 py38/lo76 的 SHA256 **已经登记**但代码不读；wheels 连清单条目都没有（`components.ini` 末尾仅注释占位）。
- **问题**：KB/EXE 走 `CheckPayload`（源哈希强校验后才复制执行），而同批分发的解压类组件完全绕过校验；zip 本身有 CRC+CRC 与 zip-slip 防护（`boot\src\Unzip.cs`），但那只能发现传输损坏，防不了**内容被替换**。
- **攻击/误操作场景**：分发链路任意一环（打包机、U 盘拷贝、网盘中转）被篡改 `python-3.8.10-embed-*.zip` / LibreOffice zip / 某个 .whl → 引导器照常解包 → 全部技能代码运行在被替换的 Python/依赖库之上（导入钩子任意代码执行）；lo76 目录混入第二个 zip 时 `zips[0]` 选中哪个不可控。
- **修复建议**：① `UnpackPy38/UnpackLo76` 与 MSU 同样走 `CheckPayload`（哈希已在 components.ini，零成本）；② 生成 `store\wheels.ini`（文件名+SHA256，可由 wheels-requirements 下载脚本顺手导出），`InstallWheels` 解压前逐个校验；③ lo76 按精确文件名取包（与 ini 对应），拒绝多包/缺包歧义。
- **修复记录（2026-11-29，0.9.15）**：新增 `boot\src\PayloadHashes.cs` 集中登记三个 zip 常量与 22 个 wheel 的 SHA256（`WheelHash(name)` 查表，未命中返回 null）；`UnpackPy38`/`UnpackLo76` 改走现成 `CheckPayload`；`InstallWheels` 解压前逐个查表校验，未登记或哈希不符一律拒绝解压并在 `firstErr` 里报出；`UnpackLo76` 改为按精确文件名 `PayloadHashes.Lo76File` 取包，目录内出现其他 zip 时拒绝，而非按 `Directory.GetFiles` 的未定义顺序挑第一个。② 用代码内常量表代替外部 wheels.ini，省掉一份需要同步的清单文件，`boot\build.ps1` 已登记新源文件。验证：`Get-FileHash` 实测 22 个 whl + 3 个 zip 与登记值逐一比对全部一致，`build-all.ps1` 四产物编译通过。

### P1-3 提权链落在 per-user 可写目录且无签名自证（本地提权面）

- **位置**：`installer\officeagent.iss:19-20`（`DefaultDirName={localappdata}\OfficeAgent`、`PrivilegesRequired=lowest`）；`boot\app.admin.manifest:7`（`requireAdministrator`）；`boot\src\BootLaunch.cs:69-86` 与 `host\src\RepairLauncher.cs:12-31`（直接 `Process.Start` 该 exe，无签名/哈希核验）；`installer\officeagent.iss:5`（自认 exe 未签名）。
- **问题**：普通用户对其安装目录有完全写权限。提权弹窗的可执行体 `{app}\boot\OfficeAgentBootAdmin.exe` 可被同用户的任意进程静默替换；用户看到的是自己熟悉的「OfficeAgent 要装组件」UAC 弹窗（未签名 → 只显示"未知发布者"），批准即以管理员运行替换后的任意代码。
- **攻击/误操作场景**：机器上已有的低权限恶意软件（浏览器释放物、恶意宏落地的 payload）监控替换 `OfficeAgentBootAdmin.exe` → 等用户（或 agent 工具 `repair_environment`）触发修复 → UAC 一路批准 → 恶意代码获得管理员权限。
- **修复建议**：① 发布前对全部 exe Authenticode 签名（iss 注释已有计划，建议提级为上线门槛），提权前校验签名/发布者；② 短期零签名替代：启动前对 `OfficeAgentBootAdmin.exe` 计算 SHA256 与随包清单比对（可复用 components.ini 机制），不符即拒绝并告警；③ 中期把提权面收敛为常驻的、安装在管理员保护目录下的最小 broker。
- **修复记录（2026-11-29，0.9.15，仅 ②）**：新增 `core\src\AdminVerify.cs`，`AdminVerify.Check(exe)` 返回 null=通过，否则返回拒绝文案。清单不落外部文件：`boot\build.ps1` 先写空占位 `build\gen\AdminHash.g.cs`，编出 `OfficeAgentBootAdmin.exe` 后用 `Get-FileHash -Algorithm SHA256` 取实际值回写，再编 `OfficeAgentBoot.exe` 与 host —— 常量随 exe 一起编译进二进制，省掉一份需要同步、也会被同样替换的清单。`boot\src\BootLaunch.cs` 的 `RestartElevated` 与 `host\src\RepairLauncher.cs` 都在 `File.Exists` 之后、`Process.Start` 之前调用 `Check`，不符即返回错误、不弹 UAC。常量长度为 0（单编 host、未跑 boot 生成）时放行，避免开发机自锁；发行版一律走 `build-all.ps1`，不会出现空值。验证：手工编 t.exe 调用 `Check`，正品 admin.exe 返回 ACCEPT，换成 `OfficeAgent.exe` 后返回 REJECT 并给出「提权引导器…与随包记录不一致（可能已被替换），已拒绝提权」；`build-all.ps1` 四产物 exit=0，14 个无头自测全部 exit=0。**残余风险（未消除）**：哈希清单与被校验的 exe 同在 `{localappdata}\OfficeAgent\boot\` 这个普通用户可写目录，同时替换两者仍可绕过 —— 哈希自证只挡「只换 exe」，不替代 ① 签名；① 与 ③ 未做，本机无 Authenticode 证书且 signtool 未安装，自签名对 SmartScreen 零增益，不冒充已签名。

## 四、P2（应修）

### P2-1 http 明文通道未禁用（下载与 LLM 端点）

- **位置**：`host\src\AgentTools.cs:373`（`download_file` 显式接受 `http://`）；`host\src\HostGuard.cs:23`（仅限 http/https、拦内网，但**不强制 https**）；`host\src\LlmClient.cs`（`BaseUrl` 用户可配任意 http 端点，`Request()` 将 `Authorization: Bearer <key>` 附于其上）。
- **问题**：两处明文都会把敏感数据暴露给链路攻击者；LLM 端点配置 http 时，**API Key 与全部会话内容（含工作表数据）明文出网**。
- **场景**：企业内网/被监听 Wi-Fi 下用户配了 `http://gateway/v1`（自建网关场景确实存在，`AllowLan` 又被打开）→ 密钥被旁路抓取；模型给出的 `http://` 下载链接被中间人替换内容。
- **修复建议**：默认仅允许 https；确需 http（内网网关）时弹一次性确认并在设置页红字标注；`download_file` 对 `http://` 至少给出确认提示。
- **修复记录（2026-11-29，0.9.16）**：`host\src\HostGuard.cs` 新增 `CheckPlainHttp(url, allowPrivate)`（返回 null=放行）与 `IsPrivateHost(host)`。规则：https 一律放行；http 且未勾「允许内网端点」直接拒；http 且勾了但目标是公网也拒（公网明文没有正当理由），只有「显式勾选 + 私网/回环」才放行。不新增 UI：复用既有的 `AppConfig.AllowLan`（设置页「允许内网端点」）作为用户的显式接受。接入 5 处：`LlmClient` 的 Send 重定向循环（每次跳转都查）、连接失败的守卫分支、`AgentTools` 首次下载与重定向循环；`SetupDialog` 保存端点前也校验一次，失败用现成 `lblResult` 红字提示（不动布局坐标，e2e 不受影响）。回归：`/guardtest` 新增 8 条 plain 用例（https 公网 ALLOW、http 公网两种 allowLan 都 REJECT、http://1.1.1.1 勾内网仍 REJECT、http 回环/localhost/192.168 勾内网 ALLOW），实测全 OK。**残余风险**：`IsPrivateHost` 对域名先解析再判私网，存在 DNS rebinding 窗口（见 P3-2）；勾选内网端点后，内网被旁路仍可抓包。

### P2-2 下载文件无完整性校验、无危险类型警示

- **位置**：`host\src\AgentTools.cs:367-457`（`DownloadFile`：HostGuard 每跳复检、200MB 上限、文件名清洗均到位，但无哈希/签名校验，落地「下载\表格」后直接以文件卡片呈现）。
- **问题**：通用下载无法预知哈希属固有局限，但对 exe/msi/js/vbs/bat 等可执行扩展名毫无差异化处理，落地后零提示。
- **场景**：模型被提示注入（恶意网页/文档内容）诱导从 http 拉取伪装成「报表模板.exe」的载荷 → 用户双击卡片即执行。
- **修复建议**：可执行/脚本扩展名落盘时在卡片与文件名上加警示（或强制改存 `.download` 后缀需手动改名）；工具 schema 支持可选 `sha256` 参数，提供时校验后才落盘；结合 P2-1 禁 http。
- **修复记录（2026-11-29，0.9.16）**：新增 `host\src\DownloadSafety.cs`（独立成类才能进无头自测）：`IsDangerousExt` 覆盖 24 个可执行/脚本扩展名（exe/msi/bat/cmd/ps1/vbs/js/lnk/jar/reg/dll/cpl/scf 等），`VerifySha256`/`HashFileHex` 做哈希核对。`download_file` 的 schema 新增可选 `sha256` 参数；落地后先核哈希，不符即删文件并报「SHA256 校验失败：期望 X，实际 Y。文件已删除，未落盘」；扩展名命中危险表则改存 `.download` 后缀（双击不会执行），返回文案明确提示「确认来源无误后再手动去掉后缀」，审计记 `sha256_verified` / `risky_ext_renamed`。回归：`/guardtest` 新增 11 条（7 条扩展名判定含 `SETUP.EXE` 大写与 `a.xlsx.exe` 双扩展名、4 条哈希用例含 `"abc"` 的公开固定值比对与空值跳过），实测全 OK。**残余风险**：调用方不给 `sha256` 时无从验真（通用下载的固有局限），此时只剩 `.download` 后缀这一层降级。

### P2-3 ProgramData 暂存目录的校验-复制-执行 TOCTOU

- **位置**：`core\src\ProcRunner.cs:18-20`（固定 `C:\ProgramData\OfficeAgent\stage`）；`boot\src\Installer.cs:99-101 / 110-112`（对**源**做 SHA256 后 `File.Copy` 到暂存，`wusa`/安装器执行的是**暂存副本**，执行前不复检）。
- **问题**：ProgramData 默认 ACL 允许 Users 创建子目录/文件。若 stage 目录曾被低权限进程预建（或争用到复制-执行间隙），提权会话执行的可替换文件与被校验文件不是同一个。
- **场景**：本机低权限恶意进程预置/替换 `stage\_install.exe` → 用户点修复 → UAC 批准 → 提权执行被调包的安装器。
- **修复建议**：① `RunWusaMsuStage/RunStageExe` 启动前对暂存文件**再算一次 SHA256**（预期值随调用传入）；② 首次创建 stage 目录时显式收紧 ACL（仅 Administrators/SYSTEM 写）；③ 修复完成后清理暂存。
- **修复记录（2026-11-29，0.9.16，仅 ①）**：`boot\src\Installer.cs` 新增 `RecheckStage(src, stagePath, sha256)` 与 `HashFileHex`。`InstallMsu`/`InstallExe` 在 `File.Copy` 之后、`RunWusaMsuStage`/`RunStageExe` 之前复检暂存副本：清单给了哈希就用清单值，没给就以**源文件实际哈希**为准（这样即使 components.ini 漏登记也仍能挡住"复制后被换"）；不符则删除暂存副本并返回「暂存副本 SHA256 与源不符（可能被中途替换），已删除并拒绝执行」。② 收紧 ACL 与 ③ 修复后清理暂存未做，故本项只把窗口从「复制到执行」缩到「复检到执行」的极小间隙，不能消除。

### P2-4 自管目录豁免架空了对配置与审计日志的保护

- **位置**：`host\src\SafetyGuard.cs:111-120`（`ExcludedRoots` 含 `%LOCALAPPDATA%\OfficeAgent` → 该目录下写/删一律 **Allow 无确认**）；`host\src\AgentTools.cs:689-726`（`delete_file` 据此可无确认删除 `config.json`、`audit.jsonl`、`stage-skill\` 内容）。
- **问题**：豁免本意是免打扰（预览缓存/中间产物），但把**安全兜底的开关载体（config.json 的 SafetyAllowPaths）、审计哈希链本体（audit.jsonl）**也一并豁免了——审计链的防篡改校验（AuditLog.VerifyChain）只能发现"改"，防不了"整文件删掉"。
- **场景**：agent 行为异常时（或被注入后）删掉 `audit.jsonl` 与 `config.json` → 操作痕迹与"始终允许"白名单、密钥槽同时消失，事后无法追溯。
- **修复建议**：① 排除目录仅豁免 **Write**，Delete 仍走 Classify；② 或对 `config.json/audit.jsonl/boot-gate.json` 等具名文件显式列入 Confirm；③ 哈希链另存一份"头指针"（最新 hash）到受保护位置（如用户文档目录），VerifyChain 先对外部指针。
- **修复记录（2026-11-29，0.9.16，取 ①+② 的折中）**：`host\src\SafetyGuard.cs` 的 `Classify` 第 3 步拆开——写仍整目录豁免（免打扰的初衷不变），删除先过 `IsSelfProtectedFile`：命中自管根目录下的 `config.json`、`memory.json`、`audit*.jsonl` 即判 Confirm（规则名「删除自管配置/审计」），子目录里的缓存/预览仍 Allow。只保护根目录直接文件，是因为那些才是"删了就有实际损失"的载体。回归：`/guardtest` 新增 5 条 self-delete 用例（config/audit/memory → Confirm，preview.png 与 cache\x.json → Allow），实测全 OK。③ 哈希链头指针外置未做——审计链仍可被"整文件删除+重建"绕过，只是现在需要用户点确认。

### P2-5 非表格、非系统盘文件的删除无确认且不可恢复

- **位置**：`host\src\AgentTools.cs:689-726`（`DeleteFile`）+ `host\src\SafetyGuard.cs:206-230`（仅「删除表格扩展名」或「系统盘」才 Confirm；`File.Delete` 物理删除，仅审计记 size/mtime）。
- **问题**：`delete_file D:\报告\终稿.docx` 直接 Allow。确认机制的覆盖面（表格+C 盘）与"删除不可逆"的实际风险面不匹配——D 盘用户的日常文档恰恰是最容易误删的对象。
- **场景**：模型对相对路径/文件名推断错误（"同名文件"）→ 无任何确认删除用户唯一拷贝。
- **修复建议**：删除统一走回收站（`SHFileOperation`/`Visual Basic.FileIO.FileSystem.DeleteFile(RecycleOption)`）；或规则改为「工作区/下载目录内表格维持现状，其余任意删除均 Confirm」；至少把 Confirm 默认按钮文案与产物卡片联动展示文件来源。
- **修复记录（2026-11-29，0.9.16）**：新增 `host\src\RecycleBin.cs`，P/Invoke `SHFileOperation` 以 `FO_DELETE | FOF_ALLOWUNDO` 把文件移入回收站。`AgentTools.DeleteFile` 改为：临时目录（`Path.GetTempPath()` 下）的中间产物仍直接物理删（那是垃圾场，扔回收站只会污染），其余一律走回收站；回收站不可用时**不降级**成物理删除，而是把错误码原样报给用户（宁可删不掉，也不要悄悄删干净）。审计记 `recycle` / `purge` 区分两种形态。回归：`/guardtest` 新增 1 条（建临时文件 → 移入回收站 → 断言返回 null 且文件已消失），实测 moved。**残余风险**：路径超 250 字符、网络共享、回收站被禁用或已满时操作会失败（明确报错，不会静默删除）；`SHFileOperation` 依赖 shell，若进程处于无 shell 的会话则不可用。

## 五、P3（备注/建议）

### P3-1 「始终允许此目录」为永久白名单
- **位置**：`host\src\SafetyConfirm.cs:68-72, 103-117`（写入 `config.json` 的 `SafetyAllowPaths`，命中即永不再问）。
- **说明**：盘根已排除（`AllowDirOf`），粒度合理，设置页可清除——属可接受设计。建议白名单追加时间戳与首次来源记录，便于用户事后回忆。

### P3-2 HostGuard 存在 DNS rebinding 窗口
- **位置**：`host\src\HostGuard.cs:30-49`（先 `Dns.GetHostAddresses` 校验）→ `AgentTools.cs:400` / `LlmClient.cs`（`HttpWebRequest` 自行二次解析）。
- **说明**：两次解析可返回不同 IP，攻击者可控 DNS 时可绕过内网拦截。出网对象为公网 LLM 端点，风险有限。建议校验通过后直连该 IP（Host 头保留域名）或二次解析比对。

### P3-3 全部二进制未签名
- **位置**：`installer\officeagent.iss:5`；`bin\pdfium.dll`、`build\**\*.exe`。
- **说明**：SmartScreen/AV 误报、UAC「未知发布者」、P1-3 的自证缺失均源于此。与 P1-3 合并整改。

### P3-4 FindRoot 按目录特征向上回溯 5 级
- **位置**：`core\src\Detect.cs:107-125`（见 `payload/runtime/store` 任一即认根）。
- **说明**：从含同名特征目录的陌生位置启动会误判根（技能/模板/探针路径全变）。建议优先以注册表卸载信息或快捷方式目标为准，特征回溯仅兜底。

### P3-5 wheels 传递依赖版本未钉死
- **位置**：`store\wheels-requirements.txt`（仅直接依赖钉版本，注释自认 pdfminer.six 连带 cryptography/cffi/pycparser 未钉）；实盘 `store\wheels\cryptography-47.0.0-cp38-abi3-*.whl` 为解析产物。
- **说明**：重建 payload 时同版本号可能拉到不同传递依赖。修复随 P1-2 的 wheels.ini 一并做「重建后与基线哈希 diff」。

### P3-6 下载文件名边界处理不完整
- **位置**：`host\src\AgentTools.cs:470-480`（`SanitizeName` 去非法字符，但 `"."`/`".."`、Win32 保留名（CON/NUL）未处理）。
- **说明**：实测 `filename=".."` 只会落到写目录失败的报错（无害），但报错文案令人困惑；保留名文件在 Win7 上创建行为异常。建议清洗后对 `.` 开头与保留名一律回退默认名。

## 六、已检查、未发现问题

- **管理员权限下的注册表/系统文件/杀进程**：已检查，未发现问题。全仓库无自写注册表（仅 `OpenSubKey` 只读：`core\src\Detect.cs:527`、`boot\src\BootLaunch.cs:28`）；无覆盖系统文件路径；进程终止仅限**自启子进程**（Job Object 整树超时击杀：`core\src\JobObject.cs`、`host\src\ToolJobGuard.cs`），Office COM 转换看门狗超时**故意不杀**用户正开着的 Excel（`host\src\ConvertEngine.cs:245-251` 返回错误）。KB/.NET/VC++ 安装均为官方原版安装器 + 编译期白名单静默参数（`core\src\ProcRunner.cs:26-74`），系统级组件可经 Windows 正常卸载；应用自身操作幂等（wusa 2359302「已安装」按成功处理，`Installer.InterpretInstallExit`）。卸载侧 `UninstallDelete` 仅清理自产目录（`officeagent.iss:101-105`）。
- **硬编码凭据/密钥/token**：已检查，未发现问题。全仓库（C#/PS/Python/iss/ini）grep 无任何 API Key、token、口令字面量；VM 辅助脚本（`tests\vm\*`、`tools\vm-*`）的口令均为运行时参数；密钥经 DPAPI（带熵，`host\src\AppConfig.cs:561-623`）落盘 `config.json`，支持环境变量 `OFFICEAGENT_API_KEY` 覆盖，git 已忽略该文件。
- **命令行/参数注入**：已检查，未发现问题。全部进程启动点集中在 7 个文件（ProcRunner/ToolRunner/JobProbeRunner/SkillRunner/BootLaunch/RepairLauncher/OpenFolder），命令行为编译期字面量或固定模板；模型参数、技能清单、网络数据只进文件（`request.json`）；`UseShellExecute=false` 为主，`OpenFolder` 以目录直开、不构造参数串；soffice 参数对路径仅做引号转义（`ConvertEngine.cs:275,288-291`）。
- **路径处理**：已检查，未发现高危问题。产物路径逐段拒绝 `..` + 扩展名白名单（`AgentTools.SafeOutputPath:545-571`）；`delete_file` 强制绝对路径、禁 `..`、只删文件不删目录；下载文件名清洗（P3-6 为边界备注）；ZIP 解压防 zip-slip/盘符/UNC + 单条目 1GB 防炸弹 + CRC（`boot\src\Unzip.cs:150-168`）；业务路径均取自 KnownFolderPath/环境变量，无硬编码业务盘符（wusa/stage 为固定系统路径，stage 的争用风险见 P2-3）。
- **payload 完整性（MSU/EXE 大件与清单）**：已检查，未发现问题。`boot\src\Installer.cs` 内嵌 SHA256 与 `store\components.ini` 逐项比对一致（kb4490628/kb4474419/kb3020369/kb3140245/kb2670838、ndp48、VC_redist x86/x64、py38 双包、lo76 共 13 项抽查全中），安装前 `CheckPayload` 强校验、失败拒绝执行；Inno complete SKU 打包前强制跑 `tools\verify-payload.ps1`。解压类组件缺口见 P1-2。
- **误操作防护与日志**：已检查，未发现问题。SafetyGuard 三态判定（系统关键目录 Deny 不可放行/Confirm/Allow）+ SafetyConfirm 桥（无 UI 环境一律拒绝、弹窗默认焦点在「取消」、Enter 不触发放行、审计记录每次裁决）；产物同名自动改名不覆盖（`AvoidOverwrite`）；AuditLog SHA256 哈希链 JSONL（跨进程文件锁、>5MB 轮转、`/audittest` 校验）；引导器与宿主均有 UTF-8 文件日志（`%LOCALAPPDATA%\OfficeAgent\logs`）。
- **出网最小化与隐私**：已检查，未发现问题。HostGuard 拒绝环回/私有/保留/CGNAT/组播段（含 IPv4-mapped IPv6 回查），LLM 与下载共用且每跳重定向复检（防 302 跳内网）；LLM 请求侧默认 L1 脱敏出网（手机号/身份证/银行卡/税号/邮箱规则脱敏 + 姓名以「员工NN」双向代称）；技能执行桥显式拒绝声明 network/officeCom 能力的技能（`SkillRunner.cs:71-80`）。

## 七、整改优先级建议

1. 先修 P1-2（几行代码、收益最大：解压类组件复用现成 CheckPayload）。
2. 再修 P1-1（把 AllowAllForTest 收敛为只跳 Confirm；README 加警示）。
3. P1-3 与 P3-3 合并推进签名；签名落地前先用哈希自证过渡。→ **2026-11-29（0.9.15）：哈希自证已落地（见四章 P1-3 修复记录）；P3-3 签名仍未做，仍应作为上线门槛。**
4. P2 各项可随 0.9.x 常规迭代消化；P2-3 的「执行前复检哈希」改动最小、建议随 P1-2 同一版本完成。
