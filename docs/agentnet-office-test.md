# Office 跨设备协作双机测试记录

2026-12-23 至 2026-12-24 · Cindy Desktop 0.1.204 · Office 开发分支 `v0.20.x` · 协议 `office-edit/2`

**结论**　在 MacBook 的 Cindy 原生「伙伴文档」面板输入后，Word、Excel、PowerPoint 均自动写入 Mac mini 的编辑副本。三种格式均可撤销，Excel 连续两次撤销逐步还原。全程无需返回原对话确认保存。三份原件的 SHA-256 均未改变。反向协作的原生选区审阅未纳入本次测试。

## 代码审查后的回归验证

12 月 24 日，在 Mac mini 和 MacBook 的独立临时目录运行修复后的构建。两端主逻辑的 SHA-256 前 12 位均为 `7f44381ef8ec`。用 SSH 转发测试消息，三种格式正向和反向共六组通过。每组覆盖建议、应用、读取、撤销、再次修改和原件校验。原生面板的记录对应下文所列的前一份安装包，本次没有重新安装。

- 同一任务再打开 13 份文档并重启逻辑页后，原交付编号和修改内容仍在，后续保存成功。
- 重启后尝试修改另一段，未确认的离线草稿保持原编号。按原版本重试后可读回该草稿。
- 暂停工作进程的写入时请求停止协作，停止回执等到写入完成才返回。此后保存被拒绝。
- 模拟反向认领的成功回执丢失，按原凭据重试两次均得到原请求编号。
- 使用相同的模拟 600 KiB 图片载荷，跨机请求从 82 次减少到 17 次。设备目录查询从 83 次减少到 2 次，文件身份检查从 82 次减少到 1 次。测试另覆盖 16 KiB 宿主上限。调用次数不代表实际网络耗时。
- 存入跨块草稿后追加 130 次回执更新。工作进程合并日志后可恢复完整草稿与最新回执，未完成写入不影响上一次结果。

## 原生面板自动保存与撤销

从 Mac mini 通过 Cindy 远程桌面操作 MacBook，使用单独复制的样本。输入后停留在编辑位置，不点保存，不按保存快捷键。先在 Mac mini 回读编辑副本，再点面板的撤销按钮并重新核对。测试目录为 `office-kit/dist/panel-test.1ocSXp`。

| 样本 | 自动保存后在 Mac mini 读到的内容 | 撤销结果 |
| --- | --- | --- |
| Auto-Word.docx | 第 4 段从「季度运营报告」变为「季度运营7报告」，其余段落不变 | 恢复原文，副本与原件逐字节相同 |
| Auto-Excel.xlsx | Summary!B2 初值 1200，保持焦点，分两次读到 120032 和 1200325 | 第一次恢复到 120032，第二次恢复到 1200，副本与原件逐字节相同 |
| Auto-PPT.pptx | 第 1 页标题由「Office 插件」变为「Office 插件92」，点「完成」前已能回读 | 标题、页面版本与全部解压文件均恢复，ZIP 封装字节有差异 |

自动保存首先写入文件所属电脑的 Office 托管副本。以上回读发生在调用 `office_delivery_status` 之前。撤销后在可写的原任务查询交付状态，三份副本均同步至样本旁。此测试没有测量从最后一次按键到写入完成的精确时长。

### 原生面板补充复测

- **Word 应用建议**　建议 `d45ddd8329708d043a252892` 仅修改第 3 段。在 MacBook 点一次「应用」，Mac mini 回读到「Office 自动保存验收」，面板显示「已保存」。直接点击撤销恢复原文。没有出现需要回原卡片保存的草稿提示。
- **PowerPoint 预览与撤销**　首次实测时预览超时，面板显示「结果待核对」，撤销提示出现 `undefined`。修复后，伙伴面板优先用 OfficeCLI 生成 PPTX 缩略图，预览失败提示刷新，撤销回执保留页码。两端更新后，面板成功显示缩略图。第 1 页标题改为「Office 插件61」，未点「完成」时已能回读。撤销后显示「已撤销第 1 页」，预览随后恢复，63 个 ZIP 条目的内容全部与原件相同。未验证本机 Microsoft PowerPoint 的 PDF 导出故障是否消失。
- **开发包核验**　两台 Mac 的本地开发版均保留 0.19.1 清单版本，未发布。修复包内 84 个文件逐一与构建目录比对一致，两台 Mac 安装的主逻辑和预览模块 SHA-256 一致。修复后重跑了同步、浏览器面板、卡片交接、安全和冒烟测试，全部通过。测试后停止了三份 Auto 样本的共享，原有伙伴文档保留。

```text
92200eccc562bcb42ba53a597b494be6ec4195b9798442bd3670fab43f90c118  office-kit-agentnet-native.cindy
97a6976c252784d1eef2a3e019eb9bbcfddb718e88c7959a359c4bd9ef06cb5b  main.js
a0f276f9f5dae46675d70dcf100ada34ed97fe0f9592a87cc747396002f54ea1  node/lib/ops/preview.cjs
```

## 测试边界

- **客户端实测**　同账号设备目录和跨机插件调用可用。两端查询到 Microsoft Office 16.118 和 OfficeCLI 1.0.166。首次检查时 Mac mini 运行旧开发版，MacBook 运行市场版，均未提供 `office_receive`。Cindy 的设备同步要求插件来源和 ID 一致。
- **双机实测**　Mac mini 和 MacBook 各自运行构建的 `main.js`、Node 工作进程及仓库样本，独立使用临时目录。`test/pair.cjs` 通过 SSH 转发 JSON 消息。宿主的设备信封、会话、卡片调用、伙伴投递由测试环境提供，脚本调用真实读取和建议工具。没有发消息给真实伙伴。正向由 Mac mini 保管文件，MacBook 认领并编辑。反向由 MacBook 保管文件，Mac mini 仅获得所选内容，建议回到 MacBook 审阅并应用。
- **浏览器实测**　Chrome 加载构建后的卡片和面板，使用模拟 Cindy 接口。通过 `--handoff` 验证卡片开着和关闭时均能直接保存，重开无需确认。三种格式均模拟输入法组词、延迟第一次回执、继续输入、读回第二次修改和两次撤销。

## 文件与请求

| 文件所属电脑 | 样本 | 修改请求编号 | 副本 SHA-256 前 12 位 |
| --- | --- | --- | --- |
| Mac mini | sample-report.docx | `683d4fbf8d889e27830e3a8d` | `690fbe599f00` |
| Mac mini | budget.xlsx | `1fe3dfbd2619e5063afc1a06` | `eca3509e1f1a` |
| Mac mini | deck.pptx | `a8df8bc695eb96e7c1177fcc` | `1645177a336c` |
| MacBook | sample-report.docx | `8a27d5c5c27d9560ec3b810e` | `8a0342bf9331` |
| MacBook | budget.xlsx | `e5499b80f4a18b4ce845d51d` | `4ac97be1b196` |
| MacBook | deck.pptx | `a4bb33708188fc75f9ca68bc` | `b06c42d662a9` |

正向在关闭卡片时应用、回读、撤销、编辑，最后通过源会话将副本同步至样本旁。反向使用临时用户目录。应用前校验版本未变，应用后检查实际内容，撤销后核对原值，再写入测试文字并回读。测试临时文件在结束后清理。

## 回归覆盖

| 入口 | 验证内容 | 结果 |
| --- | --- | --- |
| `node test/sync.cjs` | 三种格式双向交付、跨会话拒绝、选区限制、模拟一小时后访问、只读、离线、重启、回执丢失、同编号不同内容、分块传输、文件替换、停止协作 | 通过 |
| `node test/sync.cjs --handoff` | 卡片打开及关闭时保存，重开无需再点保存 | 通过 |
| `node test/sync.cjs --browser` | 任务侧栏和伙伴面板、离线重试、冲突、撤销、原件校验 | 通过 |
| `node test/sync.cjs --cards` | 三类卡片、全屏编辑、只读、建议审阅、失败恢复 | 通过 |
| `node test/safety.cjs` | 文件访问、路径和写入保护 | 30 / 30 |
| `node test/smoke.cjs` | 文档读写、渲染与工具调用 | 通过 |
| `node test/open-file.cjs`、`node test/word-pages.cjs`、`node test/pptx-overlap.cjs` | 右键打开、跨页保存与撤销、幻灯片图层 | 通过 |
| Forge 预检、打包、ZIP 校验 | 82 个包内文件逐一对照源码，OfficeCLI 仅内置三个目标平台 | 通过 |

## 原生联调记录

首次原生验证时 Mac mini 通过 Forge 原位更新，MacBook 打开同一开发构建的独立安装包。两端运行态均显示本地实例 `_ns__local__office-kit` 已批准、启用、运行，市场版实例保留且停用。MacBook 收到的包与下方 SHA-256 一致。原生验证使用 `office-kit/dist/native-office.YPlURZrW` 下的三份样本，分别按原文件名复制自仓库样本。

- **正向交付**　Mac mini 在原任务打开 DOCX、XLSX 和 PPTX。MacBook 通过 `office_receive` 返回 `received`，原任务按预告查询到 `claimed`。每次两端的交付编号完全相同。约一分钟后重复认领，三份均返回原编号。未预告编号被拒绝并返回 `SYNC_UNAVAILABLE`。
- **反向协作**　两端开发版都运行后，Mac mini 的选区接收预告成功。真实 MacBook 本机选区的提取、建议和采纳另需界面验证。此前安装切换时的一次预告未获确定回执，未用该编号认领内容。
- **原生读取与建议**　从原任务读回 Word 第三段、Excel Summary 表 A1:F5、PowerPoint 第 3 页。Word 第三段的修改建议编号为 `e5e1c44e3ae0d064997768ca`。建议生成后校验原件保持不变，无编辑副本。用户在 MacBook 面板点击「应用」，回到原对话 Word 卡片点击草稿旁的「保存」。Mac mini 回读建议为 `applied`。两份 DOCX 均通过 ZIP 校验，58 段中只有第三段被改为「Office 双机协作测试 · Mac mini 与 MacBook」，仅 `word/document.xml` 发生变化。原件指纹保持不变，同目录仅一份 `sample-report.edited.docx`。
- **Mac mini 排版检查**　Microsoft Word 和 Excel 16.118 分别渲染了第一页和 Summary 工作表。预算样本原有 D6 除零和 E6 查找缺失值两项异常，结果在渲染中可见。PowerPoint 16.118 返回 `OFFICE_NOT_RESPONDING`，锁屏期间无法确认原因。OfficeCLI 1.0.166 导出 HTML 后以 Chrome 查看第 3 页，三个指标区可见，未见文字遮挡。MacBook 只核对了引擎信息，未执行本机排版检查。

### 自动保存复测

- 上表记录自动保存版运行。正向关闭源卡片，Word、Excel、PowerPoint 从应用到返回保存回执依次为 459、501、458 毫秒。每种格式计时一次，包含 SSH 转发，用于核对一次请求完成保存，不代表原生客户端耗时。
- 已验证原对话关闭时创建完整 Office 文件、逻辑页重启后回读、原任务只读时禁止同步、重复同步无额外写入、外部编辑副本变化时保留两份内容。丢失回执先查原操作。写入过程中进程意外终止且无最终回执时需要人工核对。
- Mac mini 已通过 Forge 原位更新，更新后三个交付编号与时间均保持不变。通过 Mac mini 上 Cindy 的插件管理页面选择 MacBook，针对本地开发版执行「从 .cindy 文件更新」。MacBook 锁屏期间完成更新，市场版保留并维持停用。
- 更新后核对两台 Mac 已安装的主逻辑、编辑器、伙伴文档面板及副本写入模块，四个文件的 SHA-256 均与当前构建一致。MacBook 本地开发版处于已批准、已启用、运行中状态。
- 在两端真实 Cindy 上再次交付 Word、Excel、PowerPoint，三次均收到 MacBook 认领回执，交付编号与原记录一致。三份原件及此前保存的 Word 编辑副本指纹保持不变。解锁后的原生输入测试见本文开头。

`bc9463ebec9907e4e47585cce943d52a7a230cbfd67a1d68adc225a5d25d0ac0`  office-kit-agentnet-autosave.cindy

`8d38ab7c58225b0d4c2246848de4fd5ad73a91176c7e9606948ee5c0920328a7`  main.js

## 早期测试中的应用等待与更新恢复

- 首次实测中，用户看到「应用中」持续很久，随后收到草稿提示。原面板固定等待 5 次，每次 800 毫秒，另加跨机通信。修复后，若源编辑器最近 3.5 秒内没有请求待处理操作，源端在草稿及回执保存成功后直接返回文件名和卡片操作提示。重新打开卡片可核对修改预览。仅近期活动的卡片会尝试接收新的提交。
- 第一次更新 Mac mini 时，原网页存储中的交付编号失效，原件和编辑副本未受影响。修复版改为在 Cindy 实例的 `/kv` 保存随机索引，协作记录由工作进程分块读写并原子替换。三份文档重新交付后，再次通过 Forge 原位更新 Mac mini，三份交付编号和更新时间均保持一致，Word 编辑副本也能正常读回。
- 使用 Mac mini 修复版及 MacBook 上首次实测包中的逻辑页，重新运行 6 组双机隔离测试，全部通过。关闭源卡片时，Word、Excel 和 PowerPoint 从提交到获得草稿提示分别为 578、539 和 535 毫秒，均为一次请求、零次回执轮询。每种格式仅计时一次，包括 SSH 测试转发时间。
- 该次测试时 Mac mini 运行修复版，MacBook 使用首次实测开发版。两端均为本地来源。原生 Excel、PowerPoint 的界面应用与撤销、反向选区审阅、修复后从实际点击到提示的耗时尚未实测。

## 早期开发包校验记录

开发包沿用当前清单版本 0.19.1，未发布。以下列出本轮校验值，文件名相同的旧包不能代替本次开发包。

```text
448ff9693a7d7a87e540f982c98f18d5487ca0a27650df1b901d89aaf605965d  office-kit-agentnet-fix.cindy (83 files verified)
2386992061d8fa4bca3b786d3771e7f48208fe32b8e1c3080063727b8338c949  main.js (Mac mini after fix)
3b42bf629d160cee17f07a50ea24ca40f350fd3928ad42f5fee13ca065180a56  native / sample-report.edited.docx
0088b9548954b231bb049bc9c055f3c6af43db71085752b0689abadf2b3ec465  office-kit-agentnet-dev.cindy
258991e52dcec9cd2bb34070133930a94fd4ed456a900a36ee1a1205d9da3f58  main.js (initial build on both computers)
bfe7c350dcfb1403c62811d03c8640dd93fdd4012e35208405d4911834fb276c  sample-report.docx
445f206330d76ad78806621ed43776c126498e9e3b02febe9d15ce8dc3f20ea7  budget.xlsx
20851ad76c3629f92af83622fc65c614ad6b4fe4ad37e76ecd6c9d33ee1f2e09  deck.pptx
690fbe599f00cbe885281c77bde7df0251d5895e7ae37828f3d196bad9318a3d  Mac mini / sample-report.edited.docx
eca3509e1f1a88973f3946dd7e0274b78d9a37586228526ef766d3181a041acf  Mac mini / budget.edited.xlsx
1645177a336cfcfe5d13312bc6aac0d6ca30bd5681741bb03a5977320e45cfe1  Mac mini / deck.edited.pptx
8a0342bf93318739522a7c3d69994733125430d50871c3039ea3b323146427eb  MacBook / sample-report.edited.docx
4ac97be1b196abdd585c2711d0d3d12b227f0ea1bddddde6731805fbbe9ba63a  MacBook / budget.edited.xlsx
b06c42d662a9916f6d920d3476c60a3590562aca988975de2e6cd5498c488058  MacBook / deck.edited.pptx
```
