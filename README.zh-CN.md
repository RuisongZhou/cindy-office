# Office

让 Cindy 里的 AI 像人一样处理 Word、Excel、PowerPoint 和 PDF：把页面渲染成图片看版面、在格式之间转换、重算公式、精确读取和修改文档，并在任务右侧栏里逐页给你预览。

GitHub：[RuisongZhou/cindy-office](https://github.com/RuisongZhou/cindy-office)。遇到问题或有建议，欢迎[提 issue](https://github.com/RuisongZhou/cindy-office/issues)。

## 提供的能力

| 工具 | 作用 |
| --- | --- |
| `document_render` | 把页面、幻灯片或工作表渲染成 PNG，让 AI 检查版面、文字溢出、重叠和字体。 |
| `document_convert` | 把旧版 `.doc/.xls/.ppt` 转成 `.docx/.xlsx/.pptx`，或把文档转成 PDF、CSV、ODF、RTF、TXT、HTML。 |
| `document_recalculate` | 重算全部公式并保存结果，列出 `#REF!`、`#DIV/0!` 等错误单元格。 |
| `document_preview` | 在任务右侧栏的 **Office** 页签里打开文件：翻页、缩放、在本任务预览过的文件之间切换。文件改动后自动刷新，可以边看边让 AI 改。 |
| `document_inspect` | 读取 docx / xlsx / pptx 的结构（大纲、正文、按路径或查询读任意元素）。 |
| `document_edit` | 直接修改 docx / xlsx / pptx 并保留原有格式：文字、查找替换、表格、单元格和公式、幻灯片、形状、图片、图表。所有改动要么一起生效、要么都不生效；旧版本保留一天。 |
| `document_check` | 找问题：会让 Office 提示修复的结构错误、过期或出错的公式、超出列宽的数字、失效引用等。 |
| `document_fill` | 把模板里的 `{{key}}` 占位符填好，另存为新文件。 |
| `document_reference` | 查编辑时要用的准确元素名和属性名。 |
| `document_status` | 查看本机装了哪些引擎、缺的怎么装。 |

插件还会装一个 **office** 技能，告诉 AI 编辑 Office 文件时怎样避免悄悄丢格式（Word 的 run 格式、中日韩字体、幻灯片文字溢出、Excel 公式结果等）。

## 需要什么

- 本机装有 **Microsoft Office**（macOS）或 **LibreOffice**，用来处理 Office 文件。
  - Mac 上装了 Microsoft Word、Excel、PowerPoint 时，渲染页面、侧栏预览、导出 PDF、转换 doc/xls/ppt 和重算公式都由它们完成，AI 和你看到的就是 Office 里的样子。每个应用第一次使用时，macOS 会询问是否允许 Cindy 控制它。
  - 没有 Microsoft Office（以及 Windows、Linux 上）、处理 OpenDocument 和 CSV 文件，或 Office 应用没有响应时，改用 LibreOffice。macOS：`brew install --cask libreoffice` 或到 <https://www.libreoffice.org/download/> 下载；Windows：`winget install TheDocumentFoundation.LibreOffice`；Linux：用发行版的 `libreoffice` 软件包。
  - WPS Office 用不了：它在 macOS 上没有提供自动化接口。
- **Poppler**（可选），PDF 页面渲染更快更清晰。没有时会改用 macOS QuickLook 或 LibreOffice。
- **OfficeCLI**（可选），用于读取、编辑、检查和填充文档。请自行安装：`brew install officecli`（macOS / Linux）、`scoop install officecli`（Windows）或 `npm install -g @officecli/officecli`，详见[安装说明](https://github.com/RuisongZhou/cindy-office/blob/main/docs/officecli-install.zh-CN.md)。不装的话，只有基于 OfficeCLI 的工具不可用。

插件不会下载或安装任何东西。设置页和 `document_status` 都能看到检测结果。

## 文件与隐私

- 全部在本机处理，文件不会离开你的电脑。
- 只读写任务工作目录里的文件。转换结果写在原文件旁边，除非你要求，否则不会覆盖已有文件；计划模式下输出放在临时文件夹。
- Microsoft Office 处理的是放在 Office 自己容器文件夹里的文件副本，在后台进行，期间关闭提示框、禁用宏，结束后恢复你原来的设置；插件打开的应用在没有打开文档时空闲两分钟后自动退出。LibreOffice 使用插件自己的独立配置并禁用宏，不会改动你自己的 LibreOffice 设置。OfficeCLI 不留后台进程、不自动更新，配置放在插件自己的文件夹里。
- 渲染出的页面在临时文件夹保留一天；转换出的 PDF 和预览图缓存在用户缓存目录（`cindy-office-kit`）里，有容量上限。

## 注意

- 结果里会写明是哪个程序处理的（`converter`、`convertedWith`、`recalculatedWith`），侧栏文件名下方也会显示。某个 Office 应用这次用不了时，结果会说明原因，并注明改用了 LibreOffice。
- LibreOffice 的排版和 Microsoft Office 可能不同（换行、行高、分页），文档用到本机没有的字体时更明显。macOS 上插件这时会顺带使用 Microsoft Office 自带的字体，并把常见的中日韩 Windows 字体对应到 macOS 上的同类字体。
- 由 Excel 渲染的工作簿按各工作表的打印版式分页；由 LibreOffice 渲染时每个可见工作表算一页。
- `document_recalculate` 会重新保存工作簿；替换原文件前请检查图表、数据透视表和宏。
- 启用宏的演示文稿（`.pptm`）一律交给 LibreOffice，因为 Mac 版 PowerPoint 不能用脚本保证宏处于关闭状态。
