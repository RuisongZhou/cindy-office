# Office

让 Cindy 里的 AI 像人一样处理 Word、Excel、PowerPoint 和 PDF：把页面渲染成图片看版面、在格式之间转换、重算公式、精确读取和修改文档，并在任务右侧栏里逐页给你预览。

GitHub：[RuisongZhou/cindy-office](https://github.com/RuisongZhou/cindy-office)。遇到问题或有建议，欢迎[提 issue](https://github.com/RuisongZhou/cindy-office/issues)。

## 提供的能力

| 工具 | 作用 |
| --- | --- |
| `document_render` | 把页面、幻灯片或工作表渲染成 PNG，让 AI 检查版面、文字溢出、重叠和字体。 |
| `document_convert` | 把旧版 `.doc/.xls/.ppt` 转成 `.docx/.xlsx/.pptx`，或把文档转成 PDF、CSV、ODF、RTF、TXT、HTML。 |
| `document_recalculate` | 重算全部公式并保存结果，列出 `#REF!`、`#DIV/0!` 等错误单元格。 |
| `document_preview` | 在任务右侧栏的 **Office 预览**页签打开文件，可以翻页、缩放和切换本任务预览过的文件。文件改动后自动刷新。 |
| `document_inspect` | 读取 docx / xlsx / pptx 的结构（大纲、正文、按路径或查询读任意元素）。 |
| `document_edit` | 直接修改 docx / xlsx / pptx 并保留原有格式：文字、查找替换、表格、单元格和公式、幻灯片、形状、图片、图表。所有改动要么一起生效、要么都不生效；旧版本保留一天。 |
| `document_check` | 找问题：会让 Office 提示修复的结构错误、过期或出错的公式、超出列宽的数字、失效引用等。 |
| `document_fill` | 把模板里的 `{{key}}` 占位符填好，另存为新文件。 |
| `document_reference` | 查编辑时要用的准确元素名和属性名。 |
| `document_status` | 查看本机装了哪些引擎、缺的怎么装。 |
| `document_open` | 把 Word 或 Excel 文件显示为卡片，点击段落组或工作表即可在 Office 侧栏打开。 |
| `document_read_section` | 读取一组 Word 段落或一块 Excel 单元格，包括可编辑状态和版本。 |
| `document_propose_edit` | 在侧栏显示建议修改，供用户查看前后内容并决定是否应用。 |
| `presentation_open` | 在回复里用卡片显示一份 `.pptx` 的文件名、页数和一排可滚动的缩略图。点击缩略图可在右侧栏定位到对应页。 |
| `presentation_read_slide` | 让 AI 读取某一页的文本框，带 id、角色和这一页的版本。 |
| `presentation_propose_slide_edit` | AI 为某一页提出文字修改；你在侧栏看修改前后对照，决定是否应用。 |

### 和 AI 一起修改 Word 与 Excel

点击卡片上的 `.docx` 或 `.xlsx` 文件名即可打开右侧栏。点击卡片中的段落组或工作表，会直接定位到该处。Word 按纸张页面显示原文样式、标题、列表、表格和图片（装有 LibreOffice 时也支持显示 EMF/WMF 矢量图），可以直接在页面上改字并保留原有格式。Excel 按真实工作表样式显示列宽行高、合并单元格、配色边框、数字与日期格式、冻结窗格、公式缓存结果、带名称框的公式栏以及底部工作表标签，支持直接修改单元格和输入以 `=` 开头的普通公式。以单引号开头可以输入字面文本，例如 `'=1+1`。带签名的文件、受保护内容、Word 域和 Excel 数组公式等特殊对象以只读方式呈现。

选中段落或单元格后，可以向当前任务或 Cindy 伙伴提出修改要求，在侧栏比较修改前后的内容并选择应用或放弃。文件版本变化时，重新载入后可再提请求。手动保存和应用建议都会写到原文件旁的 `<文件名>.edited.docx` 或 `<文件名>.edited.xlsx`，支持撤销和下载。计划模式下可以浏览。Excel 在打开副本时重新计算公式，需要提前写入计算结果时可以调用 `document_recalculate`。

### 和 AI 一起改幻灯片

点击回复卡片上的文件名即可打开右侧栏的 **Office 文件**，点击缩略图会直接定位到对应页。所有幻灯片在编辑器中纵向连续排列，可在这里手动编辑、向 AI 提要求和下载。打开编辑器后，即使聊天卡片滚出视野，也可以继续编辑。卡片滚出视野后，也可在运行任务的电脑上右键任务，选择 **Office 文件** 重新打开。这样打开且没有指定文件时，标签页会显示文件列表：可在用户目录（或任务工作目录）里逐级浏览文件夹，选中 PPT、Word 或 Excel 文件后即可手动编辑或请 AI 修改。列表会回到这台电脑上次所在的文件夹；那个文件夹不存在时回到用户目录。保存时在所选文件旁边写入 `<文件名>.edited.<扩展名>`；AI 自己调用的 Office 工具仍只能访问任务工作目录。左上角的文件夹按钮可随时回到文件列表，点「返回」回到正在编辑的文件。鼠标移到文件上会出现「打开所在目录」，在访达中显示该文件；路径栏右侧的按钮可打开当前文件夹。其他电脑共享来的文件排在列表最上方。

- **所有幻灯片连续滚动显示**。视图上部的那一页是当前页（带边框），「让 AI 修改此页」针对它；滚到底时最后一页占满视图，也成为当前页。幻灯片下方只保留 AI 面板：请求和修改建议。
- **点幻灯片上的任意文字**会弹出菜单：「提出修改要求」在这个元素旁打开对话框，写下要求后请求加入对话，AI 的修改建议回到这个对话框里，可以应用或放弃；接着说「再短一点」会延续同一段对话，AI 能看到之前的要求和它上一次的建议。「编辑文字」则自己动手改。回车另起一段，Shift+回车段内换行；改动的文字沿用被替换文字的格式。空的装饰形状不会被选中。
- **让 AI 修改此页**：写下要怎么改，可以先选中一段文字。请求会固定到这一页和它当前的版本，你可以继续去改别的页。发出前会先保存或放弃未保存的修改。
- **修改建议**按词标出改动，并附应用后的效果图。**应用**才保存，**放弃**直接丢弃，已应用的修改可以撤销。AI 处理期间这一页又被改过时，建议会标为版本冲突，可以基于最新版重新生成。
- **下载**更新后的演示文稿，可继续用 PowerPoint 或 WPS 编辑。

修改保存为原文件旁边的副本 `<文件名>.edited.pptx`，原文件不会被改。编辑器不碰的部分（其他页面、图表、表格、SmartArt、图片、音视频、动画、母版）原样逐字节保留。首版只改文字：图表、表格、SmartArt、图片、音视频、墨迹、页脚和页码保持原样，按段落设置动画的文本框保持段落数量不变。

侧栏发出的请求以「由插件发送」的消息加入对话（安装、更新或第一次使用时，Cindy 会请你允许插件向任务发消息），做不到时侧栏会复制带页码和请求编号的修改指令，粘贴到输入框发送即可。

插件还会装一个 **office** 技能，告诉 AI 编辑 Office 文件时怎样避免悄悄丢格式（Word 的 run 格式、中日韩字体、幻灯片文字溢出、Excel 公式结果等）。

### 设备同步原型

用 `office_sync_share` 为本机任务中的单个 DOCX 或 XLSX 建立 15 分钟授权。默认只读。显式允许写入时，接收方可以保存到编辑副本。用 `office_sync_edit` 先读取段落组或单元格区域，再带上返回的版本保存。`office_sync_revoke` 可在授权来源任务撤销授权。

单机验证 Word 或 Excel 时，在同一任务中把两个工具的 `peer` 均设为 `loopback`。

要在另一台电脑上亲手编辑共享的文件，两台电脑需安装同一来源的 Office 插件并启用设备同步。在文件所在的任务中，用 `office_sync_share` 将指定的 PPTX、DOCX 或 XLSX 共享给接收电脑。允许编辑时明确指定 `writable: true`。在接收电脑上右键任意任务，选择 **Office 文件**，共享来的文件列在最上方，下面是本任务的文件；也可以从右侧栏「+」菜单打开 **Office 文件**，它不属于任何任务：同样列出共享来的文件和用户目录的文件，可以手动编辑，请 AI 修改则需要从任务里打开。共享的文件会注明它在源电脑上的文件夹。PPT 用幻灯片编辑器，Word 和 Excel 用文档编辑器。可刷新列表或切换其他已共享文件。保存和撤销作用于源电脑的编辑副本。授权到期后，在源任务重新共享。

## 需要什么

- 本机装有 **Microsoft Office**（macOS）或 **LibreOffice**，用来处理 Office 文件。
  - Mac 上装了 Microsoft Word、Excel、PowerPoint 时，渲染页面、侧栏预览、导出 PDF、转换 doc/xls/ppt 和重算公式都由它们完成，AI 和你看到的就是 Office 里的样子。每个应用第一次使用时，macOS 会询问是否允许 Cindy 控制它。
  - 没有 Microsoft Office（以及 Windows、Linux 上）、处理 OpenDocument 和 CSV 文件，或 Office 应用没有响应时，改用 LibreOffice。macOS：`brew install --cask libreoffice` 或到 <https://www.libreoffice.org/download/> 下载；Windows：`winget install TheDocumentFoundation.LibreOffice`；Linux：用发行版的 `libreoffice` 软件包。
  - WPS Office 用不了：它在 macOS 上没有提供自动化接口。
- **Poppler**（可选），PDF 页面渲染更快更清晰。没有时会改用 macOS QuickLook 或 LibreOffice。
- **OfficeCLI**（可选），用于读取、编辑、检查和填充文档。请自行安装：`brew install officecli`（macOS / Linux）、`scoop install officecli`（Windows）或 `npm install -g @officecli/officecli`，详见[安装说明](https://github.com/RuisongZhou/cindy-office/blob/main/docs/officecli-install.zh-CN.md)。不装的话，只有基于 OfficeCLI 的工具不可用。

插件不会下载或安装任何东西。设置页和 `document_status` 都能看到检测结果。

## 文件与隐私

- 发送 Word 或 Excel 修改请求后，当前任务或伙伴会收到修改要求，并可读取对应版本的一组段落或一块单元格，包括所选内容以外的同组文字。使用云端模型时，这些内容可能发送到设备外处理。
- 文件转换、渲染、预览和手动编辑在运行任务的设备上处理。这些操作不会把文档发送给 AI 模型。
- 发送幻灯片修改请求或追问时，当前任务的 AI 会收到你输入的要求、该页文字（包括选区以外的文字）、文件路径，以及相关的历史请求和建议。任务使用云端模型时，这些内容可能离开设备进行处理。
- 只读写任务工作目录里的文件。转换结果写在原文件旁边，除非你要求，否则不会覆盖已有文件；计划模式下输出放在临时文件夹。
- Microsoft Office 处理的是放在 Office 自己容器文件夹里的文件副本，在后台进行，期间关闭提示框、禁用宏，结束后恢复你原来的设置；插件打开的应用在没有打开文档时空闲两分钟后自动退出。LibreOffice 使用插件自己的独立配置并禁用宏，不会改动你自己的 LibreOffice 设置。OfficeCLI 不留后台进程、不自动更新，配置放在插件自己的文件夹里。
- 幻灯片修改和 AI 请求按任务、按演示文稿分开保存，别的任务看不到也无法应用。最近 30 次修改的撤销快照保存在用户缓存目录。
- 渲染出的页面在临时文件夹保留一天；转换出的 PDF 和预览图缓存在用户缓存目录（`cindy-office-kit`）里，有容量上限。

## 注意

- 结果里会写明是哪个程序处理的（`converter`、`convertedWith`、`recalculatedWith`），侧栏文件名下方也会显示。某个 Office 应用这次用不了时，结果会说明原因，并注明改用了 LibreOffice。
- LibreOffice 的排版和 Microsoft Office 可能不同（换行、行高、分页），文档用到本机没有的字体时更明显。macOS 上插件这时会顺带使用 Microsoft Office 自带的字体，并把常见的中日韩 Windows 字体对应到 macOS 上的同类字体。
- 由 Excel 渲染的工作簿按各工作表的打印版式分页；由 LibreOffice 渲染时每个可见工作表算一页。
- `document_recalculate` 会重新保存工作簿；替换原文件前请检查图表、数据透视表和宏。
- 启用宏的演示文稿（`.pptm`）一律交给 LibreOffice，因为 Mac 版 PowerPoint 不能用脚本保证宏处于关闭状态。
- `main.js` 和编辑卡片（`ui/editor.html`）是生成文件。请修改 `logic/` 和 `ui/` 下的源文件，再运行 `node scripts/build.cjs`；目录结构见 `docs/architecture.md`。`node test/smoke.cjs` 用 `test/fixtures/` 里的示例文件跑一遍核心编辑流程。
