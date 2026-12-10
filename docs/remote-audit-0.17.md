# Office Kit 0.17.x 远程任务审计

## 摘要

1. 从 A 查看同账号 B 上的任务或伙伴对话时，Office 工具、Node worker、OfficeCLI、Microsoft Office 和源文件均在 B。A 可以渲染远程 MCP App 卡片；`workdir_is_local` 描述的是执行宿主与文件系统的关系。（H `renderer/lib/makerTransport.ts:236–246,354–357`、`main/mcp-integrations/ghost.ts:2805–2810,2893–2903`；P `logic/core.js:18–26,49–60`）
2. `ghost_call` 生成独立卡片。PPT 卡片能浏览幻灯片；Word/Excel 卡片只列文件和单元摘要。整份编辑器、输入框与回复下方的编辑按钮、任务右键和普通预览页都缺少直接进入 A 上远程任务侧栏的通路。（H `main/mcp-apps/pluginCardsCore.ts:79–95`、`renderer/cindy-brain/PluginUiContributions.tsx:91–115`；P `ui/embed-shell.js:374–425`）
3. 当前已有两条跨机路径。源任务可用 `office_sync_share` 将单文件授权给 A，由 A 的全局 **Office 文件** 面板手动编辑；也可通过 Cindy 文件芯片下载到 A 后独立编辑。前者在 B 保存编辑副本，后者在 A 产生独立副本。（P `logic/device-sync.js:223–273`、`ui/remote-panel.js:10–31`；H `renderer/lib/remoteFileOpen.ts:103–126`）
4. 双机设置已有宿主桥接。A 可以从 B 的插件详情打开设置页，页面请求转发到 B 的逻辑页与 worker。页面目前把目标设备写成“本机”，仍需双机验证引擎检测与自定义 OfficeCLI 保存。（H `renderer/features/plugin/RemotePluginConfiguration.tsx:233–244`、`main/cindy-brain/index.ts:9532–9540`；P `settings.js:51–75,310–369`）
5. `v0.1.171-beta` 保留上述原生入口限制；本地 `origin/main` 已支持远程交互视图的静态代码包，现有任务级 `open-resource` 仍仅本机。0.17.x 宜先补卡片、下载、现有共享和写入守门，再向宿主申请远程普通任务中的编辑入口。（M `main/mcp-apps/host.ts:585–595`、`main/mcp-apps/operations.ts:120–121`）

## 1. 范围和证据

- **P（插件）** 路径相对本仓库。审计对象为 `v0.17.x` 的 `d565ac2`，清单为 schema 3、版本 0.16.3，最低 Cindy 0.1.170。逻辑入口与编辑页由 `scripts/build.cjs:3–11,18–33,55–87` 生成，报告引用源文件。（P `ghost.json:1–32`）
- **H（最低版本宿主）** 和 **M（较新主干）** 的 `main/`、`renderer/` 路径均相对 `/Users/aa/Projects/cindy-upstream/apps/desktop/src/`。**R（手册）** 路径相对同一宿主的 `apps/desktop/resources/system-skills/cindy-plugin-creator/references/`。以 Git 已有对象读取，未切换分支。H 为 `v0.1.170`（`4f8bf69fbf`，2026-12-09），按本地标签创建日期最新的是 `v0.1.171-beta`（`fc94a48704`，2026-12-09），最新稳定 0.1.x 标签是 H。版本号更高的 `v1.0.0` 指向 2026-07-25 的 `4f9dcce883`。本地 `main` 是较旧的 `0369f963a2`；表中的较新主干是本地已记录的 `origin/main`（`502063c19a`，2026-12-10）。**未验证**公网是否有更新的 refs，部分主干 blob 也不在本地仓库。联网后只读查询 refs 并在有完整对象的 checkout 复核即可。
- 本报告为源码核对。**未验证** A/B 双机运行、纯无界面 Host、手机以及各引擎实机表现。默认 A、B 为已授权远控的同账号 Desktop，B 持有任务和工作目录；另列出 SSH 工作区及共享访客差异。远端模型推理可以与文件所在宿主分离，判定应以实际的宿主和工作区为准。（R@H `plugin-agent-tasks.md:399–422`、`plugin-session-context.md:21–36`）

## 2. 数据、进程和调用链

| 对象 | A 查看端 | B 执行端与证据 |
| --- | --- | --- |
| 任务与伙伴对话 | 已绑定设备的任务，经 `makerApiForSticky` 选中 B，`maker:send` 走设备 RPC。远程伙伴把 canonical session 绑定到伙伴主机，再渲染同一个会话视图。 | B 处理该轮、使用 B 的已安装插件。远程伙伴的只读或离线状态仍由宿主裁决。（H `renderer/lib/makerTransport.ts:205–207,236–246,354–357`、`renderer/features/bots/RemoteBotSessionView.tsx:109–125,162–176,231–240`） |
| `main.js` | A 上独立打开本机 Office 全局面板时，A 也可启动自己的实例。 | B 的派发器按安装实例启动逻辑页，将 `tool-call` 投到 B 的 Electron WebContents。插件按 `tool` 调 handler、以 `callId` 回 `tool-result`。（H `main/cindy-brain/pipeDispatcher.ts:217–246,292–295,499–523`、`main/cindy-brain/runtime/electronSandboxAdapter.ts:63–78,581–605`；P `logic/host.js:28–54`、`logic/core.js:90–92`） |
| Node worker、渲染转换引擎 | A 的本机应用能力只用于 A 上另开的本机文件。 | `cindy.node.request` 从 B 的逻辑页进入 B 的 Node broker，其 Electron utility process 加载随包 worker。worker 在 B 探测和运行 OfficeCLI、Microsoft Office、Poppler/QuickLook。Microsoft Office 使用 macOS 的 AppleScript 或 Windows 的 PowerShell/COM，效果取决于 B 的系统、安装和授权。（H `main/cindy-brain/index.ts:10123–10139`、`main/cindy-brain/nodeRuntimeBroker.desktop.ts:67–96`；P `ghost.json:1090–1095`、`logic/core.js:49–69`、`node/lib/officecli.cjs:102–125,316–325`、`node/lib/msoffice.cjs:175–181,543–554,574–596`、`node/lib/engines.cjs:11–21,111–120`） |
| 文件、缓存和编辑副本 | 远程卡片收到元数据与预览响应；文件下载后，A 才有可独立打开的副本。全局面板的设备同步传的是授权操作和响应。 | 源文件与副本默认留 B；渲染图、PDF、临时输出与索引也由 B 的 worker 写。相对路径以 B 的 `workdir` 为基准。（P `node/lib/paths.cjs:16–22,46–65,99–118`、`node/lib/deck/store.cjs:109–141`、`node/lib/document/editor.cjs:308–330`；H `renderer/lib/remoteFileOpen.ts:34–47,103–126`） |
| 侧栏与卡片 | A 渲染获准的独立卡片，HTML 由 B 供片，卡片工具由 B 处理。A 的全局 Office 面板是 A 安装实例的页面。 | 旧任务页 HTML 和 `BroadcastChannel` 属 B 本机插件分区，`cindy.taskView()` 只往 B 的 shell 窗口广播。普通任务级 MCP App 原生视图也由本机宿主绑定。（H `main/mcp-apps/ipc.ts:178–188,243–249,373–399`、`main/cindy-brain/index.ts:5229–5240`、`main/cindy-brain/taskViewSlot.ts:16–33,83–106`；P `logic/core.js:8–12`） |

**`ghost_call` 和 `session_context`。** 外层工具参数指定插件身份、工具及参数，调用不指定 A/B 设备。执行端按当前调用环境解析会话和插件，剥除上游提供的 `session_context`，根据可信任务快照重建后才派发。快照的 `remoteHostId === null` 且 `workingDir !== null` 才得 `workdir_is_local=true`，只读取决于任务权限及计划模式；快照缺失或对不上时是 `false/true`。因此 B 持有的本地工作区在 B 看来通常是 `true`，即使操作者在 A。SSH 文件系统归另一台机器，B/本机逻辑收到的则是 `false`，Office 文件工具报错 `REMOTE_WORKDIR`。字段用于业务判断，不能当作查看端设备、用户是否远程或文件授权的凭据。（H `packages/cindy-tools/src/ghost/mcpServer.ts:1457–1469,1500–1505`、`main/mcp-integrations/ghost.ts:648–668,2440–2478,2769–2810,2893–2931`、`packages/plugin-protocol/src/hostCapabilities.ts:137–162`；R@H `plugin-session-context.md:21–37`；P `logic/core.js:18–33`、`node/lib/paths.cjs:34–43`）

**页面工具调用。** A 的 `McpAppCard` 用原会话定位 B，并将 MCP App IPC 带 `deviceId`。B 用 `device:<controller>` 标识调用方，按卡片、插件实例、版本及会话核验，允许的页面工具再按 app audience 走插件调用链。Office 的 `presentation_ui` 从宿主注入上下文绑定任务，拒绝缺少 session 的调用。历史卡片仍依赖 B 上的插件、批准、索引和文件。共享任务访客的普通卡片明确降为静态文字，已有的页面任务走另一条权限链。（H `renderer/components/chat/McpAppCard.tsx:215–237,420–421`、`main/mcp-apps/ipc.ts:178–188,243–249`、`main/mcp-apps/host.ts:553–581,990–1002`、`main/mcp-apps/service.ts:209–232`、`main/device-link/sharedTaskDispatch.ts:217–229`；P `ghost.json:1130–1147`、`logic/pages.js:356–371`）

## 3. A 上逐项入口盘点

“可用”指源码已有匹配的消费链和业务实现，双机表现均未实测。以下以 H 为基线。

| 入口 | 判定 | A 上的现状、归属与证据 |
| --- | --- | --- |
| 独立 MCP App 文件卡片，`presentation_open` / `document_open` | **部分可用** | B 的 `ghost_call` 成功后创建新的 `mcp-app:<uuid>` 记录，页面消费 `_meta.officeDeck/officeDocument`，模型结果剥除 `_meta`。同账号设备可载入随包单文件 HTML。PPT 有缩略图、翻页和展开预览；Word/Excel 渲染文件标题和段落组/工作表摘要。**插件缺陷**是仅在 `viewId==='slide-card'` 时显示可点击的编辑入口；独立卡片没有该原生 view 身份。即使放开该判断，**宿主**仍限制 `cindy.ui.open` 到已绑定的本机视图。（H `main/mcp-integrations/ghost.ts:2921–2932`、`main/mcp-apps/pluginCardsCore.ts:27–31,47–57,79–95`、`main/mcp-apps/host.ts:565–569`、`main/mcp-apps/hostUi.ts:27–32,100–125,207–213`；P `logic/editor-tools.js:13–31,81–96`、`ui/embed-shell.js:135–155,185–202,234–249,374–425,450–456`） |
| 工具正文 `tool.body` 的 `slide-card`（PPT 和 DOC 共用） | **不可用** | **宿主**禁用远程会话的工具正文贡献，远程文件来源也触发禁用。**插件与实际消息结构不匹配**，规则匹配的是原始 action row 的工具名和 `sourcePlugin.pluginId`，而外层走 `ghost_call`、业务卡片另有独立消息。实跑不同引擎的外层工具名映射未验证，本机需抓 action row 和独立卡片各自的 clientId、toolName。（H `renderer/cindy-brain/PluginUiContributions.tsx:91–115,776–800`、`renderer/components/chat/AgentActionRow.tsx:662,1073–1075`；P `ghost.json:1188–1202`） |
| `composer.header` 的编辑按钮 | **不可用** | **宿主**在 `remoteHostId` 或 `deviceLinkDeviceId` 存在时不挂载该 header。插件默认隐藏；打开/改过文件后按任务发布，冷启动用 `cindy.ping()` 恢复已登记消费者。0.1.170 是当前包最低且源码确认可用的宿主，最早引入版本未验证。（H `renderer/components/new-chat/ChatInput.tsx:8154–8158`、`main/cindy-brain/index.ts:10123–10128`；P `ghost.json:2–3,1172–1179`、`logic/pages.js:76–106,140–169`、`logic/host.js:57–65`） |
| `turn.footer` 的编辑按钮 | **不可用** | **宿主**将远程会话贡献候选清空，回复结束后本机才有机会挂载。**插件缺陷**是靠登记顺序猜回复的 clientId，按钮随最新 offer 移动；冷启动时已可见的 footer 只作基线，内存中的 offer 不从索引恢复。普通重启、回滚与并行回复的实际错绑未验证。（H `renderer/cindy-brain/PluginUiContributions.tsx:91–115`、`renderer/components/chat/AssistantMessage.tsx:346`；P `ghost.json:1180–1187`、`logic/pages.js:69–89,108–153`、`logic/host.js:57–65`） |
| 任务右键 `session.menu`「Office 文件」 | **不可用** | **宿主**筛除有设备 ID 的任务和访客。即使强行显示，任务 `resourceViewId` 也只在本机挂载。B 有本机任务上下文时仍可用该入口。（H `renderer/features/cc-agent/sidebar/SessionTaskMenu.tsx:252–256,465–466`、`renderer/features/right-sidebar/plugins/plugin-task/index.tsx:79–105`；P `ghost.json:1151–1171`） |
| 旧 `taskView`「Office Preview」 | **不可用** | **宿主**只向 B 的 shell 发送打开请求。A 的普通远程任务过滤本机任务插件。宿主已有 `taskView.remote`，契约面向同时声明 `liveScreen` 的设备画面，Office 未声明且该例外不会把 `cindy.taskView()` 转成通用跨电脑打开动作。（H `main/cindy-brain/taskViewSlot.ts:16–33,83–106`、`renderer/features/right-sidebar/tabAvailability.ts:136–146`；R@H `plugin-task-view.md:51–55,100–116`；P `ghost.json:24–27`、`logic/pages.js:33–43`） |
| 全局 **Office 文件**（用户所称 mainView） | **部分可用** | 当前清单实际声明右侧全局 `panel`。A 需安装启用 Office；可浏览 A 的用户目录，也能读取 B 显式共享给 A 的单文件。共享可翻整份 PPT、阅读 Word/Excel 单元、在可写 grant 下手动保存/撤销；无需从 B 的任务右键进入。自动发现 B 当前任务文件、共享原件下载、在面板向 B 的任务发 AI 修改请求均缺接口。**插件已有旁路与产品缺口**。（H `renderer/features/right-sidebar/tabAvailability.ts:152–157`、`renderer/features/right-sidebar/plugins/plugin-view/index.tsx:51–75`；P `ghost.json:28–32`、`logic/pages.js:275–354`、`logic/device-sync.js:18–25,98–161,319–343`、`ui/remote-panel.js:10–31`、`README.zh-CN.md:50–56`） |
| Office 设置 `settingsHtml` | **可用，有设备与授权前提** | A 的本机设置显示 A；A 显式进入 B 的插件详情配置时，在线且宿主报告 `settingsPage` 就加载 B 的包内设置页。A 的专属分区用远程 BroadcastChannel 桥将请求发给 B，B 启动逻辑页并运行 worker。**插件缺陷**是文字“本机/这台电脑”从 A 看容易误读，OfficeCLI 路径应填写 B 上的路径。引擎读写实测未验证，按 §7 双机验证。（H `renderer/features/plugin/RemotePluginConfiguration.tsx:131–147,233–244`、`renderer/cindy-brain/GhostSettingsWebview.tsx:285–306`、`main/cindy-brain/remotePluginSettingsController.ts:183–216,376–399`、`main/cindy-brain/remoteSettingsBroadcast.ts:17–43,46–68`、`main/cindy-brain/mobilePageService.ts:329–359,740–783`、`main/cindy-brain/index.ts:9424,9518–9540`；P `settings.js:51–75,98,141–153,310–369`、`logic/pages.js:374–384`） |
| `document_preview` | **不可用（A 上交互预览）** | B 有本地文件时可以渲染并建索引，之后请求 B 打开旧任务页。**插件缺陷**是把本机广播被接收当成“用户现在看到”，或者在没有窗口时抛 `SIDEBAR_UNAVAILABLE`；预览图已经被 worker 从返回结果中去掉。**宿主限制**是没有 A 的目标窗口落点和实际可见回执。用独立卡片、文件链接或明确标注用途的渲染图片降级；渲染输出的临时路径仍位于 B。（H `main/cindy-brain/taskViewSlot.ts:83–106`；P `logic/office-tools.js:12–21,49–76`、`node/lib/ops/preview.cjs:361–385`） |

## 4. 插件文件边界与设备同步

### 路径、权限和保存

- **输入边界有效。** 工具路径经 `requireWorkdir`、`realpath` 和包含关系检查，拒绝远程路径、跨根目录的符号链接、不支持的扩展和超 300 MiB 的文件。由用户在编辑器文件清单选择时，`picked` 允许本机 home 中的绝对路径，且以文件所在目录为新 `root`。面板可显式收养记录到插件创建的任务；原文件留原位。需要保留“模型输入”和“用户所选文件”两套边界。（P `node/lib/paths.cjs:25–65,78–97`、`logic/pages.js:233–246,296–314`、`node/lib/ops/preview.cjs:498–515`）
- **边界仍可收紧。** `requireWorkdir` 只拒绝 `local === false`；由宿主解析后的正常值是布尔值，但内部调用漏传时可过。OfficeCLI 的 edit/fill 以真值判断 `readOnly`，而插件将缺失值解析为 `null`；当前 H 会为实际调用注入布尔值，风险在未来新增入口或直接 worker 调用。预览按 docId 重新 realpath 时没有再次检查已记录的 root；PPT 读包直接使用有效路径，比 DOC 编辑器 `verifyPath` 更宽。建议每次读写都校验根目录和真实路径，对写入要求显式可写，并把图片分片绑定会话和记录。`image-chunk` 目前只传 chunk ID 与偏移。（P `logic/core.js:18–26`、`node/lib/paths.cjs:34–43`、`node/lib/officecli.cjs:480–484,572–576`、`node/lib/ops/preview.cjs:242–273,398–404`、`node/lib/deck/store.cjs:91–97`、`node/lib/document/editor.cjs:55–62,92–115`、`logic/pages.js:38–42,203–206`）
- **保存位置与并发。** 三类编辑器在源文件旁生成 `<name>.edited.<ext>`，文件名占用时选带序号的新名字。DOCX/XLSX 有按路径串行、版本校验、首写独占链接和提交恢复；PPT 按 docId 串行，按单页版本检测冲突，首个副本通过临时文件 rename 发布。不同任务的 docId、或多个 worker 同时选择首个空名时，PPT 有竞争窗口，实际是否覆盖取决于交错及系统，未验证。只读任务的转换输出进执行端临时目录，OfficeCLI 写任务文件被拒，原生编辑器写入要求当前调用明确可写。（P `node/lib/util.cjs:224–230`、`node/lib/deck/store.cjs:55–61,109–141`、`node/lib/deck/slides.cjs:168–186`、`node/lib/document/editor.cjs:70–89,109–140,308–330`、`node/lib/paths.cjs:99–118`）
- **显示名需要设备。** 普通 `display` 是相对任务根目录的路径，home 文件可显示 `~`，而副本 `editDisplay` 常相对记录 root。把这些字符串贴到 A 会出现同名路径歧义。共享收件箱已提供设备名及来源目录，但相对路径落在根目录时目录可能为空，来源设备上实际保存路径也会被折叠为“源电脑副本”。建议各入口统一展示“设备 + 任务内相对路径／所选文件夹 + 保存到”，A 上下载时再展示 A 的落盘路径。“在访达/资源管理器中显示”只应作用于持有文件的设备。（P `node/lib/paths.cjs:64,72–76,96,133–135`、`node/lib/deck/store.cjs:99–114,131–141`、`node/lib/ops/preview.cjs:234–240`、`logic/device-sync.js:112–118,153–168,329–336`）

### 索引、缓存和共享授权

- **逻辑隔离与物理缓存分开。** 预览索引是执行电脑的单一 JSON，记录通过 `sessionId + docId` 查验，打开时按会话与源路径复用；预览每会话上限 12、全索引上限 300。全局面板用合成 session `office-panel`，仅额外列出自己收养的 `panelTask`。PDF 缓存按内容和引擎键复用，文件列表上次目录由整台电脑共享。在 worker 中的索引队列只约束单进程；同机不同安装实例/账号共享缓存根目录、竞争淘汰和旧卡片过期需验证。A 若要缓存 B 的卡片位置或下载，键应至少含设备、任务、插件实例和文件版本，不能只用 sessionId 或显示路径。（P `node/lib/engines.cjs:11–21`、`node/lib/ops/preview.cjs:21–23,36–71,362–395,459–515`、`node/lib/ops/shared.cjs:43–97`、`node/lib/ops/files.cjs:65–89`、`logic/pages.js:50–56,67–74,275–279`）
- **共享工作流已有实质功能。** 在 B 的源任务用 `office_sync_status` 选 A，再用 `office_sync_share` 发单文件 grant，默认只读，`writable:true` 需明确授权且 B 当前任务可写。两端需同一插件身份和宿主允许的设备链路。15 分钟、最多 20 个 lease，协议校验设备、票据、文档及版本；共享画面内容和版本更新来自 B。A 的全局面板可以编辑已有 grant，不应自动扩大共享范围。PPT、Word、Excel 目前的共享编辑范围沿用插件自己的编辑器，Word 以段落为主，Excel 以单元格值和公式为主。（H `main/cindy-brain/deviceSyncSlot.ts:70–80,162–184,217–228`；P `ghost.json:556,962–998,1209`、`logic/device-sync.js:5–25,58–79,177–200,223–285`、`README.zh-CN.md:50–56`）
- **共享写权限可能变旧。** lease 把创建时的 `ctx` 存为 `access`，后续保存、撤销直接用旧值。DOC 校验当前磁盘根与 session 一致，但 `readOnly` 仍来自旧快照，PPT 只检查它是可写且属于原会话。面板收养的本机任务文件也使用人工构造的 `readOnly:false`。应为共享写入明确规定“源任务进入计划模式、改目录、关闭、撤权时如何处理”，从可信宿主取得即时状态，或者把面板用户操作明确限定为与任务分离的用户文件授权并由宿主执行该边界。不能用页面自报的权限替代。（P `logic/device-sync.js:98–111,129–143,238–266`、`logic/pages.js:319–348`、`node/lib/deck/store.cjs:117–128`、`node/lib/document/editor.cjs:120–140`）
- **体积和重试。** 设备同步 JSON 上限 48 KiB，PPT 图片单图上限 850 KiB 以 base64 字符数计、按 24 KiB 切块，版本冲突检查覆盖多类保存，但协议没有跨设备写入的操作回执查询。Excel 会缩小默认范围再降级为少格式数据，复杂 Word 页面、长表/幻灯片清单仍可能超限。卡片另有宿主的远程文档限额。共享审计需区分超时与失败，重连先读版本/结果，分段读取按文档版本和身份绑定。（P `logic/device-sync.js:7–16,87–126,144–152,177–213,346–373`；H `main/mcp-apps/host.ts:645–655`）

## 5. 宿主能力和版本差异

| 能力 | `v0.1.170` 和本地最新标签 `v0.1.171-beta` | 本地 `origin/main` 与 Office 影响 |
| --- | --- | --- |
| 普通远程任务的原生任务侧栏、菜单及动态按钮 | 两个标签的 `tabAvailability.ts:136–157`、`plugins/plugin-task/index.tsx:79–105` 和 `SessionTaskMenu.tsx:252–256` 均限制。H 的 `native-interest` 只在本机 IPC 接受，`open-resource` 依赖本机绑定。 | 主干同样保留任务过滤、本机 `resourceViewId` 与 `open-resource` 限制。升级主干不能单独恢复现有编辑入口。（M `renderer/features/right-sidebar/tabAvailability.ts:136–157`、`renderer/features/right-sidebar/plugins/plugin-task/index.tsx:79–105`、`renderer/features/cc-agent/sidebar/SessionTaskMenu.tsx:263`、`main/mcp-apps/ipc.ts:278,394–397`、`main/mcp-apps/operations.ts:120–121`；H `main/mcp-apps/ipc.ts:269–274,380–399`、`main/mcp-apps/operations.ts:109–113`） |
| 远程 MCP App HTML 和代码包 | 已有同账号卡片、已绑定页面任务的远程挂载。声明 `assetRoot` 的代码包只在执行端，本插件现有编辑 HTML 是单文件，同时也受远程消息大小和本机专用文件引用限制。beta 手册仍写本机限制。（H `main/mcp-apps/host.ts:553–569`、`main/mcp-apps/operations.ts:89–110`；R@H `plugin-host-ui.md:450–471`；R@beta `plugin-host-ui.md:471,503`；P `scripts/build.cjs:3–9`） | `d7afa4c8ed`、`d805377a32`、`92cf512564` 增加执行端、远程桌面客户端和手机的代码包路径。主干 Desktop 已可在协商且可用时分块拉取、挂载缓存包；共享访客不走该包路径，本机专用文件仍拒绝。手机代码细节和实际线上开关未验证（本地缺相应 blob），宜在完整 checkout 及实机核对。代码包扩展的是前端资源供片，普通远程任务侧栏的入口选择仍见上一行。（M `main/mcp-apps/host.ts:585–595`、`main/mcp-apps/remoteViews.ts:169–230`） |
| 插件页面任务、设备任务页及远程设置 | 已有 `open-session` 的插件页面任务，需 `createPage` 绑定及 `sessions.source='plugin-page'`；同账号远程端可渲染，获准访客沿共享任务链。已有用于设备画面的 `taskView.remote`、用于选设备配置的设置页，以及声明 `mobile.channels` 的独立移动投影。（H `main/mcp-apps/operations.ts:89–107`、`main/mcp-apps/pluginSession.ts:33–80`、`main/device-link/sharedTaskDispatch.ts:217–229`；R@H `plugin-agent-tasks.md:229–234`、`plugin-task-view.md:100–116`、`plugin-mobile-pages.md:1–15`） | 主干的代码包可用于合适的远程页面；Office 可以试验单独的页面任务或卡片全屏编辑，前者须显式绑定 B 原任务的文档与访问权。当前 Office 没有配置页面任务流，现有 `panelTaskFor` 创建的是普通任务。（M `main/mcp-apps/remoteViews.ts:184–230`；P `logic/pages.js:296–313`、`ghost.json:1105–1108,1150–1163`） |
| 文件传输与 handoff | Cindy 文件芯片支持复制、下载和用 A 上的应用打开。 `ghost_call.attachments` 是明确交给插件的附件副本，工具需声明 `cindy_handoff_files`，通过 `handoff:` 引用读取；`dir/save_dir` 为受宿主管理的过户票据。宿主存储分享也以独立副本为单位；这些接口和设备同步的单文件编辑授权用途不同。（H `renderer/components/chat/useFileChipContextMenu.tsx:107–135,197–205,303–312`、`renderer/lib/remoteFileOpen.ts:28–47,73–89,103–126`、`packages/cindy-tools/src/ghost/mcpServer.ts:1480–1495`；R@H `plugin-files-and-library.md:254–287,299–331`） | 在已读的主干文件芯片与 Host UI 位置白名单中，未发现文件芯片插件贡献。两标签及主干的 `packages/plugin-protocol/src/hostUi.ts:3–11` 有 `message.menu`、`workdir.menu` 等，缺文件级菜单及可交付给插件的原生文件令牌。现成下载可以做变通，文件芯片一键交给 Office 尚需新增宿主入口。（H/M `packages/plugin-protocol/src/hostUi.ts:3–11`；H `renderer/components/chat/useFileChipContextMenu.tsx:241–312`） |
| `cindy.host.call`、任务和伙伴接口 | 已有。声明 `agent.hostTools` 即可使用批准组内方法，`files` 访问获准目录引用，`history` 读取特定历史；某些方法支持明确 device，跨电脑历史附件有限制。 `targets` 只列本机可用目标；不能凭一个路径用它打开任意 B 文件。（R@H `plugin-host-tools.md:8,37–65`、`plugin-files-and-library.md:71–83`、`plugin-event-subscriptions.md:13–16`、`plugin-agent-tasks.md:255–268,584–595`；H `main/cindy-brain/index.ts:10130–10139`） | 未验证主干是否扩展了个别 host 工具的作用域。已查证的远程 MCP App 新供片接口仍拒绝执行端专属文件引用；Office 清单当前只申报 `agent.tasks` 与 `targets`，没有 `hostTools`。用 `host.call` 前须在目标版本发现具体方法和授权能力。（M `main/mcp-apps/host.ts:590–595`；P `ghost.json:1105–1108`） |

## 6. 问题清单

| 编号 | 严重度 × 归属 | 复现思路 | 修复或变通 |
| --- | --- | --- | --- |
| R1 | **阻断 × 宿主限制** | B 新建普通任务和伙伴对话，各生成三个格式，A 在会话内检查侧栏、输入框、回复下方及任务右键，B 本机作对照。（H `renderer/components/new-chat/ChatInput.tsx:8157–8158`、`renderer/cindy-brain/PluginUiContributions.tsx:96–106`、`renderer/features/cc-agent/sidebar/SessionTaskMenu.tsx:252–256`、`renderer/features/right-sidebar/plugins/plugin-task/index.tsx:79–105`） | 当前走 A 全局 Office 的共享文件或文件芯片下载。原位置入口需宿主支持，见 H1。 |
| R2 | **严重 × 插件可修** | 本机和 A 各用 `ghost_call` 打开 PPT、Word、Excel。观察独立卡片来源、PPT 缩略图、Word/Excel 摘要和是否出现可执行动作。（P `ghost.json:1130–1147,1188–1202`、`ui/embed-shell.js:374–425`；H `main/mcp-apps/pluginCardsCore.ts:79–95`） | 为独立卡片设计独立入口。优先让 PPT 缩略图和 Word/Excel 节/表预览在卡片内可用，给出下载或共享路径。把原生“打开侧栏”绑定真实能力和回执。 |
| R3 | **严重 × 插件可修** | 关闭 B 主窗口后从 A 调 `document_preview`，再以 B 有窗口但 A 远程查看重试，比较 B 打开动作、工具返回及 A 的可见性。（P `logic/office-tools.js:49–76`、`node/lib/ops/preview.cjs:375–385`；H `main/cindy-brain/taskViewSlot.ts:93–106`） | 区分已准备预览、B 已接收打开请求、A 已挂载。没有可确认的 A 落点时给预览卡、文件链接或有限页图。H1 提供可见回执后再恢复“已显示”。 |
| R4 | **严重 × 插件可修，实时授权查询可能需宿主** | B 给 A 可写 lease 后切计划模式、换工作目录、归档或撤销共享，A 界面停在旧版本后保存/撤销。再测试全局面板已收养的文件。对比未显式可写的普通调用。（P `logic/device-sync.js:108–111,137–143,238–285`、`logic/pages.js:325–333`、`node/lib/officecli.cjs:480–484,572–576`） | 统一显式写权限校验。实时源任务权限拿不到时保持只读，或收敛到宿主发放、可撤销且有明确语义的文件写 grant。写请求加操作 ID 与结果查询。 |
| R5 | **严重 × 插件可修** | 两个任务打开同一 PPT，两个会话并发首存。另在隔离测试项目让已索引文件变为指向根外测试文件的符号链接，重新预览或读取。用两个 session 核对图像分片是否只能被发起方读取。（P `node/lib/deck/store.cjs:55–61,91–97,109–141`、`node/lib/ops/preview.cjs:242–273`、`logic/pages.js:38–42`） | 读写前重新验证文件身份与根目录，缓存读取绑定记录；PPT 首写改为防覆盖发布，参考 Word/Excel 的独占发布与恢复。 |
| R6 | **严重 × 需宿主新增能力** | A 从 B 文件芯片右键下载同名文件，再到 A 的 Office 全局面板打开，观察两个源设备的文件身份和编辑结果去处。（H `renderer/components/chat/useFileChipContextMenu.tsx:241–312`、`renderer/lib/remoteFileOpen.ts:103–126`、`packages/plugin-protocol/src/hostUi.ts:3–11`） | 新增受控的文件芯片动作及带来源、授权、版本的交接引用，见 H2。下载和在 A 编辑的操作应明确标成副本。 |
| R7 | **一般 × 插件可修** | 文件生成后让后台休眠或重启，历史卡片保留。连续产生多次回复、滚动显隐、回滚后，核对 footer 对应回复及缩略图恢复。分别从 A 查 A/B Office 设置里的设备和路径。（P `logic/pages.js:50–56,69–89,108–153,258–266`、`logic/host.js:57–65`、`settings.js:51–75`） | 恢复按任务和文件版本绑定的导航状态；拿不到可信回复 ID 时保留卡片和输入框的正确入口。设置继承宿主目标设备标签。 |
| R8 | **一般 × 插件可修** | 共享后测试超 48 KiB 清单、复杂表格/Word 页面、断线重连、过期与丢回复。跨任务打开足量文件触发索引淘汰，并在不同账号/安装实例重试旧卡片。（P `logic/device-sync.js:7–16,144–152,177–213,319–373`、`node/lib/ops/preview.cjs:36–55,60–71,377–383`） | 按需分页、分片、清晰的过期和重开提示，分区键带设备/实例。避免把传输超时表现成编辑已失败或自动再写一次。 |

除直接可见的源码分支外，表内并发结果、过程中切计划、过期/重连及复现表现均**未验证**。测试时应使用独立测试目录和同名无关文件，记录 A/B 各自文件哈希、当前会话标识、逻辑页收到的任务上下文、入口落点和写入回执。

## 7. v0.17.x 路线图

| 优先级 | 归属 | 工作量 | 可交付结果 |
| --- | --- | --- | --- |
| **P0** | 插件 | 小 | 修订工具描述、技能交付步骤和成功回执。最终 Office 文件同时给可下载的任务内文件链接及适用的卡片，注明 B 源文件；`document_preview` 诚实描述投递范围。设置和面板统一标明设备。技能现有描述承诺整份打开和编辑按钮，且只允许单页预览作为特定用途，应加远程降级分支。（P `skills/office/SKILL.md:14–17,29–45`、`logic/office-tools.js:49–76`、`ui/embed-shell.js:185–202,374–425`） |
| **P0** | 插件 | 中 | 收紧路径、分片和写权限，修 PPT 首写竞争。共享与全局面板采用可验证的权限模型。没有实时可写依据时提供只读预览，保留失效/撤销与版本冲突提示。（P `node/lib/paths.cjs:34–65`、`node/lib/deck/store.cjs:109–141`、`node/lib/document/editor.cjs:308–330`、`logic/device-sync.js:108–111,137–143`） |
| **P0** | 插件 | 中 | 把现有 B 共享 → A 全局 Office 面板做成可发现的工作流。共享确认说明文件、A 设备、读写范围、到期和保存位置，结合收件箱状态给明确打开指引。A/B 保持同一插件来源。用户明确要本机副本时走文件芯片下载，不静默扩大权限。（P `logic/device-sync.js:216–285,319–343`、`ui/remote-panel.js:10–31`） |
| **P1** | 插件 | 中至大 | 原型验证同账号远程卡片内的全屏编辑。可沿同一 B 原会话工具路由，增加明确允许的读取与确认写动作，为 Word/Excel 加节/表分页。验证全屏所需的 Host SDK、写操作审批及额度后再发布。若走 `tasks.createPage`，独立校验页面任务与 B 原会话之间的文件绑定与权限；普通任务索引不能直接在新页面任务使用。（H `main/mcp-apps/ipc.ts:178–188,419–425`、`main/mcp-apps/pluginSession.ts:33–80`；P `logic/pages.js:360–371`、`node/lib/ops/preview.cjs:65–71`） |
| **P1** | 宿主 H1 | 大 | 增加远程普通任务的原生视图和动作绑定。用专门的远程授权和可见回执接入 Office 原任务。（H `main/mcp-apps/operations.ts:109–113`；M `main/mcp-apps/operations.ts:120–121`） |
| **P2** | 宿主 H2 | 中至大 | 文件芯片直接交给获批 Office 处理，复用宿主现有远程文件传输与 handoff 概念。优先支持清晰的一次性 A 端副本，后续再增加 B 上的编辑与保存回执。（H `renderer/lib/remoteFileOpen.ts:103–126`、`packages/plugin-protocol/src/hostUi.ts:3–11`；R@H `plugin-files-and-library.md:254–287`） |

### 宿主需求草稿

**H1 · 从 A 打开 B 的普通任务插件编辑器。** 用户从获准的 B 普通任务或伙伴对话卡片点击“在 Office 中编辑”后，A 的该任务侧栏可挂载 B 已批准实例的任务级 MCP App 视图。宿主绑定来源设备、源任务、插件身份及批准版本，并将工具调用交给 B，每次写入按 B 当前任务权限重新核验。按钮和菜单逐步接到同一机制，回复贡献提供准确的回复 ID。返回 A 实际挂载的回执，设备离线、旧端或权限变化返回具体失败原因。验收覆盖普通对话与伙伴、只读/计划模式、归档、撤权、两台 B 类设备同名文件与共享访客；访客编辑须显式授权。（现有限制见 H `main/mcp-apps/ipc.ts:269–274,380–399`、`main/mcp-apps/hostUi.ts:27–32,207–213`；M `main/mcp-apps/operations.ts:120–121`）

**H2 · 从文件芯片交接指定 Office 文件。** 对 PPTX、DOCX、XLSX 暴露文件级插件动作。由宿主按用户点击授权确定源设备、源任务、单文件和模式，提供有期限的文件引用；插件无需解析远端绝对路径。第一阶段支持将副本下载到 A 并交给 A 的插件，校验大小与版本并报告落点。B 原位编辑模式沿 H1 的任务/文件授权，在 B 生成副本并回报路径。验收包括 Windows/macOS 混合设备、过期令牌、离线、源内容已变化及取消传输。（现有下载与交接见 H `renderer/components/chat/useFileChipContextMenu.tsx:127–135,303–312`、`renderer/lib/remoteFileOpen.ts:103–126`；R@H `plugin-files-and-library.md:254–287`）

### 发布前验证

1. 双机分别安装 H 和 beta，B 在普通任务、远程伙伴对话中各生成三种文件。打开工具卡、PPT 展开、Word/Excel 摘要，核对 A、B 的输入框、footer、右键和侧栏；用受控的 SSH 工作区以及仅共享历史权限的访客作负向对照。（H `packages/plugin-protocol/src/hostCapabilities.ts:137–162`、`renderer/components/chat/McpAppCard.tsx:215–237`；P `ui/embed-shell.js:374–425`）
2. A 先打开本机 Office，再进入 B 的远程插件设置，比较两台机器可识别的引擎与配置；对 B 的 OfficeCLI 路径执行受控校验、保存和读回，再在 A 检查配置范围。另核对 B 没有可用主窗口时的 `document_preview` 错误提示。（H `renderer/features/plugin/RemotePluginConfiguration.tsx:233–244`、`main/cindy-brain/taskViewSlot.ts:93–106`；P `settings.js:310–375`、`logic/pages.js:374–384`）
3. 逐个分享三种格式，先只读、再可写；验证保存、撤销、冲突、过期及重连。让 A 下载同一文件并独立编辑，比较 A 的副本、B 的源文件和 B 的编辑副本。按 R4、R5 注入权限变化及并发。（P `logic/device-sync.js:98–161,223–285`、`node/lib/deck/store.cjs:109–141`、`node/lib/document/editor.cjs:308–330`）
4. 用完整主干对象构建两端，分别打开现有单文件卡片、声明 `assetRoot` 的示例卡片和插件页面任务，验证版本协商、包不可用时的回退、访客与手机。最后再用原有 Office 任务右键入口确认普通任务级视图限制。（M `main/mcp-apps/host.ts:585–595`、`main/mcp-apps/remoteViews.ts:169–230`、`renderer/features/right-sidebar/plugins/plugin-task/index.tsx:79–105`）
