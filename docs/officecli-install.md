# Install OfficeCLI

[中文](officecli-install.zh-CN.md)

The Office plugin for Cindy uses [OfficeCLI](https://github.com/iOfficeAI/OfficeCLI) (Apache-2.0) for `document_inspect`, `document_edit`, `document_check`, `document_fill` and `document_reference`. Everything else in the plugin (render, convert, recalculate, preview) works without it.

**The plugin does not download, install or update OfficeCLI.** Install it yourself with one of the methods below. The plugin then finds it automatically.

## Install

### With an Agent

In **Cindy → Plugins → Office → Settings**, click **Copy install prompt**. Paste it into an Agent chat running on the same computer and under the same user account as the Office plugin. The prompt links to the [official OfficeCLI instructions](https://officecli.ai/SKILL.md) and asks the Agent to verify the installed version. When it finishes, click **Check again** on the OfficeCLI card.

### From a terminal

Pick one.

| System | Command |
| --- | --- |
| macOS / Linux (Homebrew) | `brew install officecli` |
| Windows (Scoop) | `scoop install officecli` |
| Any system with Node.js (npm) | `npm install -g @officecli/officecli` |

Alternatives:

- **Official install script** (macOS / Linux): `curl -fsSL https://raw.githubusercontent.com/iOfficeAI/OfficeCLI/main/install.sh | bash`. On Windows (PowerShell): `irm https://raw.githubusercontent.com/iOfficeAI/OfficeCLI/main/install.ps1 | iex`. These run a script from the internet; read it first if you prefer.
- **Manual download:** get the binary for your system from the [releases page](https://github.com/iOfficeAI/OfficeCLI/releases) (`officecli-mac-arm64`, `officecli-mac-x64`, `officecli-linux-x64`, `officecli-linux-arm64`, `officecli-win-x64.exe` or `officecli-win-arm64.exe`), rename it to `officecli` (`officecli.exe` on Windows), make it executable (`chmod +x officecli`) and put it in a folder the plugin looks in (see below). Running `officecli install` instead also puts it on your PATH, but it additionally installs OfficeCLI's skill into the AI tools it finds; skip that if you do not want it.

## Check that it works

```
officecli --version
```

It should print a version number such as `1.2.3`. Then open **Cindy → Plugins → Office → Settings** and click **Check again**. The OfficeCLI card shows **Installed** with the version and location. The `document_status` tool reports the same.

## Where the plugin looks

The plugin runs the first `officecli` it finds in:

- every folder on your `PATH`;
- macOS / Linux: `/opt/homebrew/bin`, `/usr/local/bin`, `~/.local/bin`, `~/bin`;
- Windows: `%LOCALAPPDATA%\OfficeCLI` and `%LOCALAPPDATA%\Programs\OfficeCLI`.

Cindy checks the official installer's default destinations (`~/.local/bin` on macOS and Linux, `%LOCALAPPDATA%\OfficeCLI` on Windows) even if it started before installation. Cindy may miss custom locations that are only on the terminal's `PATH`. On macOS and Linux, you can link a working installation into a detected location:

```
mkdir -p ~/.local/bin && ln -sf "$(which officecli)" ~/.local/bin/officecli
```

## Update and remove

Use the tool you installed it with: `brew upgrade officecli`, `scoop update officecli`, `npm update -g @officecli/officecli`, or run the install script again. To remove it, use `brew uninstall officecli`, `scoop uninstall officecli` or `npm uninstall -g @officecli/officecli`.

The plugin runs OfficeCLI with its self-update, automatic skill installation and resident background process turned off, and with its settings kept in the plugin's own folder. This does not change how a copy you run yourself in a terminal behaves; to stop it from updating itself there, run `officecli config autoUpdate false`.

## Coming from plugin version 0.11.0 or earlier

Older versions of the plugin had an **Install OfficeCLI** button that downloaded a copy into the plugin's folder. That copy is no longer used. You can delete the `officecli` file (`officecli.exe` on Windows) in:

- macOS: `~/Library/Application Support/cindy-office-kit/officecli/`
- Windows: `%LOCALAPPDATA%\cindy-office-kit\officecli\`
- Linux: `~/.local/share/cindy-office-kit/officecli/`

Install OfficeCLI with one of the methods above to keep using the editing tools.

## Problems

Open an issue at [RuisongZhou/cindy-office](https://github.com/RuisongZhou/cindy-office/issues).
