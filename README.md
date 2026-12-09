# gongwen-format · 公文排版

把 Word（`.docx`）文稿一键排成公文格式：自动识别标题、主送机关、各级标题、附件说明、发文机关署名、成文日期，按《公文格式》常用标准重排字体、字号、行距、页边距和页码。

本项目既是 **DeepSeek Harness（DSH）技能包**，也可以脱离 DSH 单独当命令行工具使用。

## 功能

- 自动识别：
  - 标题（二号方正小标宋 / 无字体时宋体加粗，居中）
  - 副标题（标题下居中短句，楷体三号居中）
  - 主送机关（顶格）
  - 一级标题 `一、`（黑体三号）
  - 二级标题 `（一）`（楷体三号）
  - 三级标题 `1.`、四级标题 `（1）`（仿宋三号）
  - 附件说明、发文机关署名、成文日期
  - 可选版头：份号、密级、紧急程度、签发人、发文字号（上行文自动把发文字号与签发人合并为一行）
  - 段落样式为 `Heading 1/2/3` 的标题（即使没有编号前缀）
- 版式：
  - A4，页边距 上 3.7 / 下 3.5 / 左 2.8 / 右 2.6 cm
  - 正文三号仿宋、固定行距 28 磅、首行缩进 2 字
  - 标题固定行距 35 磅
  - 每页 22 行、每行 28 字
  - 页码“－1－”：宋体四号，单页居右、双页居左（奇偶页不同）
- 文字颜色统一为黑色；表格保留原有底色与文字颜色，避免深底色表格黑字看不清。

## 下载使用（推荐）

在 [Releases](https://github.com/chenjingwen001108-debug/gongwen-format/releases) 页面下载：

| 版本 | 适合谁 | 说明 |
| --- | --- | --- |
| `gongwen-format.exe` | 不想装 Python | 双击运行，选 Word 文件即可自动排版（约 16 MB） |
| `gongwen-format-portable.zip` | 不想装 Python，且 exe 被拦 | 解压后双击 `启动公文排版.bat`，自带 Python（约 22 MB） |
| 源码 + `install.ps1` | 已装 Python / 用 DSH | 一键装到 DSH 技能目录 |

> exe 未做代码签名。若 Windows 11 的“智能应用控制（Smart App Control）”或单位电脑的 WDAC/AppLocker 提示
> “已被应用控制策略阻止”，这是系统安全策略、不是病毒；请改用便携版，它由官方签名的 Python 启动，不受该限制。

## 安装（DSH）

把整个目录复制到 DSH 的技能目录：

```powershell
Copy-Item . "$env:USERPROFILE\.dsh\skills\gongwen-format" -Recurse -Force
```

重启或新开会话后，`gongwen-format` 技能即可用。上传 Word 后说一句“按公文格式排版”即可触发。

### 一键安装（Windows，推荐）

1. 在仓库页面点 **Code → Download ZIP**，解压；
2. 右键 `install.ps1` → **使用 PowerShell 运行**（或执行）：

   ```powershell
   powershell -ExecutionPolicy Bypass -File .\install.ps1
   ```

3. 脚本会自动完成：检测 Python（3.9+）→ 安装 `python-docx` → 复制到 `%USERPROFILE%\.dsh\skills\gongwen-format` → 跑一遍自检。

> 如果提示“禁止运行脚本”，先在 PowerShell 执行一次
> `Set-ExecutionPolicy -Scope CurrentUser RemoteSigned`，然后重试。
> 如果电脑没装 Python，先装 https://www.python.org/downloads/ （勾选 Add Python to PATH），或安装 DeepSeek Harness（自带 Python）。

安装完成后重启 DSH 或新开会话即可使用。

## 命令行用法

```powershell
python scripts/format_gongwen.py 输入.docx 输出.docx
```

可选参数：

| 参数 | 说明 |
| --- | --- |
| `--strict-fonts` | 严格写入规范字体名（方正小标宋简体、仿宋_GB2312、楷体_GB2312），不做本机替换 |
| `--title-font 字体名` | 覆盖标题字体 |
| `--keep-header` | 保留原文档页眉（默认清空，公文不使用页眉） |
| `--table-size 12` | 表格字号（磅），默认小四 12 |
| `--table-line 0` | 表格行距（磅），默认 0 表示单倍行距 |
| `--json 报告.json` | 输出排版报告 |

依赖：Python 3.10+、`python-docx`（`pip install python-docx`）。

## 字体说明

规范字体（方正小标宋简体、仿宋_GB2312、楷体_GB2312）多数电脑未安装。脚本会检测本机字体并自动替换为等效字体：

| 规范字体 | 缺失时替换为 |
| --- | --- |
| 方正小标宋简体 | 宋体（加粗） |
| 仿宋_GB2312 | 仿宋 |
| 楷体_GB2312 | 楷体 |

需要与上级机关完全一致时：安装规范字体后加 `--strict-fonts` 重新生成。

## 示例

`examples/` 下有两份示例：

- `sample_input.docx`：未排版的《通知》
- `sample_upward.docx`：未排版的带版头《请示》
- `sample_output.docx` / `sample_upward_out.docx`：排版后的效果

重新生成示例：

```powershell
python examples/make_examples.py
python scripts/format_gongwen.py examples/sample_input.docx examples/sample_output.docx
python scripts/format_gongwen.py examples/sample_upward.docx examples/sample_upward_out.docx
```

## 效果预览

- 通知（下行文）：[sample_output.pdf](examples/sample_output.pdf)
- 请示（上行文，带份号、密级、紧急程度、发文字号与签发人）：[sample_upward_out.pdf](examples/sample_upward_out.pdf)

在 GitHub 上直接点开 PDF 即可预览；下载后用 WPS / Word 打开也可查看。

## 目录结构

```
gongwen-format/
├── SKILL.md                  # DSH 技能说明（触发条件、流程）
├── README.md
├── LICENSE                   # MIT
├── install.ps1               # Windows 一键安装脚本
├── gongwen_gui.py            # 图形界面（双击选文件）
├── scripts/format_gongwen.py # 排版脚本
├── references/format-spec.md # 排版规范底稿
├── assets/                   # 图标
├── packaging/                # 打包说明（exe / 便携版）
└── examples/                 # 示例文稿与效果 PDF
```

## 限制

- 仅支持 `.docx`；`.doc` 请先另存为 `.docx`。
- 不生成红头（已排好的红头保留原样；纯文字机关名称会自动排成红色小标宋）。
- 版记（抄送、印发机关、印发日期）保持原样。
- 标题过长自动换行时可能把“通知”“请示”等词拆到两行，需要人工微调标题。

## 许可证

[MIT](LICENSE)
