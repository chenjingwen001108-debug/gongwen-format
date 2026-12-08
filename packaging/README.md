# 打包说明

本目录用于生成两种“小白友好”的分发版本，产物放在 `dist/`（已被 .gitignore 忽略），最终通过 GitHub Releases 发布。

## 1. 免安装 exe（PyInstaller）

```powershell
python -m pip install pyinstaller
python -m PyInstaller --noconfirm --clean --onefile --windowed `
  --name gongwen-format --icon assets\app.ico `
  --paths scripts --add-data "assets;assets" gongwen_gui.py
```

产物：`dist/gongwen-format.exe`（约 16 MB）。

> 注意：exe 未做代码签名。Windows 11 开“智能应用控制（Smart App Control）”或单位开启 WDAC/AppLocker 时，会被提示“已被应用控制策略阻止”。这不是病毒，是系统策略；此类电脑请使用下面的便携版，或直接安装源码版。

## 2. 免安装便携版（自带 Python）

思路：复制一份完整的 CPython 运行时（官方签名，系统不会拦），只保留 `docx`、`lxml`、`typing_extensions` 等必要包，再加上程序文件，用一个 bat 启动。

目录结构：

```
portable/
├── python/                # CPython 运行时（python.exe / pythonw.exe / Lib / DLLs / tcl）
├── gongwen_gui.py         # 图形界面
├── scripts/               # 排版脚本
├── assets/                # 图标
├── examples/              # 示例
└── 启动公文排版.bat        # 双击启动
```

`启动公文排版.bat`：

```bat
@echo off
chcp 65001 >nul
cd /d "%~dp0"
start "" "%~dp0python\pythonw.exe" "%~dp0gongwen_gui.py"
```

压缩成 zip 后作为 Release 附件发布（约 22 MB）。

## 3. 发布到 GitHub Release

产物上传到 Release 附件，而不是提交进仓库，避免仓库体积膨胀：

- `gongwen-format.exe`：免安装单文件
- `gongwen-format-portable.zip`：免安装便携版
