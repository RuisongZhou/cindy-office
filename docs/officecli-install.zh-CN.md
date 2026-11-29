# 安装 OfficeCLI

[English](officecli-install.md)

Cindy 的 Office 插件用 [OfficeCLI](https://github.com/iOfficeAI/OfficeCLI)（Apache-2.0）提供 `document_inspect`、`document_edit`、`document_check`、`document_fill` 和 `document_reference`。插件的其它功能（渲染、转换、重算、预览）不需要它。

**插件不会下载、安装或更新 OfficeCLI。** 请用下面任意一种方式自行安装，装好后插件会自动找到。

## 安装

任选一种。

| 系统 | 命令 |
| --- | --- |
| macOS / Linux（Homebrew） | `brew install officecli` |
| Windows（Scoop） | `scoop install officecli` |
| 已装 Node.js 的任意系统（npm） | `npm install -g @officecli/officecli` |

其它方式：

- **官方安装脚本**（macOS / Linux）：`curl -fsSL https://raw.githubusercontent.com/iOfficeAI/OfficeCLI/main/install.sh | bash`；Windows（PowerShell）：`irm https://raw.githubusercontent.com/iOfficeAI/OfficeCLI/main/install.ps1 | iex`。这会运行网上的脚本，不放心可以先读一遍。
- **手动下载：** 到[发布页](https://github.com/iOfficeAI/OfficeCLI/releases)下载对应系统的程序（`officecli-mac-arm64`、`officecli-mac-x64`、`officecli-linux-x64`、`officecli-linux-arm64`、`officecli-win-x64.exe` 或 `officecli-win-arm64.exe`），改名为 `officecli`（Windows 上是 `officecli.exe`），加上执行权限（`chmod +x officecli`），放进插件会查找的文件夹（见下文）。也可以运行 `officecli install` 让它自己加入 PATH，但它还会把 OfficeCLI 的技能装进它找到的 AI 工具里；不想要就别用这个办法。

## 确认装好了

```
officecli --version
```

应该输出类似 `1.2.3` 的版本号。然后打开 **Cindy → 插件 → Office → 设置**，点刷新按钮：OfficeCLI 卡片会显示**已安装**以及版本和位置。`document_status` 工具给出的结果相同。

## 插件在哪里找

插件运行它找到的第一个 `officecli`，查找位置：

- `PATH` 里的每个文件夹；
- macOS / Linux：`/opt/homebrew/bin`、`/usr/local/bin`、`~/.local/bin`、`~/bin`；
- Windows：`%LOCALAPPDATA%\OfficeCLI` 和 `%LOCALAPPDATA%\Programs\OfficeCLI`。

Cindy 是桌面应用，可能看不到你终端里的 `PATH`。如果终端里 `officecli --version` 正常，设置页却显示**未安装**（用 npm 或 nvm 安装时常见），把它链接到上面某个文件夹：

```
mkdir -p ~/.local/bin && ln -sf "$(which officecli)" ~/.local/bin/officecli
```

## 更新与卸载

用当初安装它的工具：`brew upgrade officecli`、`scoop update officecli`、`npm update -g @officecli/officecli`，或者重新运行安装脚本。卸载用 `brew uninstall officecli`、`scoop uninstall officecli` 或 `npm uninstall -g @officecli/officecli`。

插件运行 OfficeCLI 时会关闭它的自动更新、自动安装技能和常驻后台进程，并把它的配置放在插件自己的文件夹里。你自己在终端里运行的那一份不受影响；想让它在终端里也不自动更新，运行 `officecli config autoUpdate false`。

## 从插件 0.11.0 及更早版本升级

旧版插件有「一键安装 OfficeCLI」按钮，会把一份程序下载到插件的文件夹里。这一份现在不再使用，可以删除下面文件夹中的 `officecli` 文件（Windows 上是 `officecli.exe`）：

- macOS：`~/Library/Application Support/cindy-office-kit/officecli/`
- Windows：`%LOCALAPPDATA%\cindy-office-kit\officecli\`
- Linux：`~/.local/share/cindy-office-kit/officecli/`

想继续使用编辑类工具，请用上面任意一种方式自行安装 OfficeCLI。

## 遇到问题

到 [RuisongZhou/cindy-office](https://github.com/RuisongZhou/cindy-office/issues) 提 issue。
