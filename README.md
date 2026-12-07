# SRT 字幕转课程文稿

把已有的多讲 SRT 整理成分章节的 Word 文稿。有配套视频时，智能体可按字幕时间码查看课件画面，把疑似错词、数字或方位标红，附上原句和判断依据。你可以直接改 Word，确认后再导出带目录和书签的正式 PDF。

## 哪些 AI 可以用

模型负责读字幕、判断疑词和编写章节。本地 Python 脚本负责调用 LBM、抽帧、生成 Word 和导出 PDF，脚本不调用模型 API。不同智能体可以复用同一套规则和工作文件，疑词判断仍取决于模型和所见证据。

| 使用方式 | 如何开始 |
| --- | --- |
| Codex（已跑通完整流程） | 将技能放入 Codex 的技能目录，在聊天里用 `$srt-to-manuscript` 调用。 |
| Claude Code 本地终端 | 将整个技能目录放到 `~/.claude/skills/srt-to-manuscript/`，在会话中输入 `/srt-to-manuscript` 并附课程路径。此接入方式依据官方文档，尚未在本项目中端到端实测。[Claude Code 技能说明](https://code.claude.com/docs/en/skills) |
| 其他能读写本地文件、运行命令的智能体 | 把仓库放在它能访问的目录，让它先读 `SKILL.md`，再按第 3 步处理课程。核对课件还需要能查看脚本提取的图片；听辨口播需要能处理音频。 |
| 只有聊天或 API 接口的模型 | 把字幕片段和相关课件图交给模型，它可以整理文字和给出疑词候选。要执行整套流程，需要由本地程序或操作者传递文件、运行脚本并接回结果。 |

## 1. 安装技能和运行工具

以下步骤适用于 Windows PowerShell，项目已在 Python 3.10 上运行。已装好技能和依赖的电脑，可以直接从第 2 步开始。

1. 在本机准备好 Git、Python，以及能正常打开文档的桌面版 WPS 文字或 Microsoft Word。最后一步会调用办公软件的 Windows COM 接口完成分页和 PDF 导出。
2. 安装 LBM，让 PowerShell 能找到 `lbm` 命令。技能会用它逐讲归档并回读字幕原文。[LBM 安装说明](https://github.com/sxing77/lossless-block-memory#readme)
3. 在 PowerShell 选择技能存放位置。下面以通用目录为例。如果要让工具按名称发现技能，把第一行换成表中对应的目录。已有仓库副本时，直接把 `$repo` 设为该副本的绝对路径，从安装 Python 依赖那行继续。

| 用途 | PowerShell 中的目录设置 |
| --- | --- |
| 通用本地目录 | `$skills = 'D:\skillhub'` |
| Codex 个人技能目录（本机已验证） | `$skills = Join-Path $env:USERPROFILE '.codex\skills'` |
| Claude Code 个人技能目录 | `$skills = Join-Path $env:USERPROFILE '.claude\skills'` |

```powershell
$skills = 'D:\skillhub'
$repo = Join-Path $skills 'srt-to-manuscript'
New-Item -ItemType Directory -Force -Path $skills | Out-Null
git clone https://github.com/sxing77/srt-to-manuscript.git $repo
python -m pip install python-docx opencv-python numpy Pillow PyMuPDF pywin32 imageio-ffmpeg
```

检查下面三条命令。最后一条应显示字幕输入路径和工作目录的用法；它只显示帮助，不会处理课程。

```powershell
python --version
lbm --version
python (Join-Path $repo 'scripts\prepare.py') --help
```

## 2. 准备课程文件

每讲准备一份 SRT。手头只有视频时，先用自己的字幕工具（例如 get video SRT）导出 SRT。把每讲的视频与字幕放在同一目录，扩展名前的文件名保持一致。给文件名加上讲次编号，整套课会按自然顺序排列。

```text
D:\课程\摄影入门\
├── 01、认识曝光.srt
├── 01、认识曝光.mp4
├── 02、快门与运动.srt
└── 02、快门与运动.mp4
```

只有字幕的讲次也能成稿，文中会注明“仅据字幕”。一讲存在多个同名视频时，可在请求里写明要用的文件。

## 3. 让智能体生成 Word 校对稿

使用通用本地目录时，把下面的技能路径和课程路径换成实际位置，发给智能体。只处理一讲时，也可以直接给出一个 `.srt` 文件的完整路径。

> 请先读取 D:\skillhub\srt-to-manuscript\SKILL.md，按其中的规则和脚本处理 D:\课程\摄影入门。按讲次合并成一份 Word，每讲按主题分段。用同名视频校对字幕，疑点标红，先给我校对稿。

智能体会先清点和回读字幕，再逐讲阅读、合并被时间码切开的句子，去掉寒暄、推广和重复内容，保留讲解步骤、例子和限定条件。遇到疑词时，模型依据**当前讲次**的上下文和相关画面给出候选。证据不足的地方会保留原词或注明缺失，供你回看视频。

打开交付的 **Word 校对稿**。正文里的红色词有编号，例如 `L002-Q1` 表示第 2 讲第 1 个疑点。到文末的“疑点校对表”找到同一编号，就能看到视频文件名、起止时间、SRT 原句和修改依据。

## 4. 校对并导出正式 PDF

| 你审稿后的情况 | 发给智能体的指令 |
| --- | --- |
| 整篇已看过，接受当前写法 | “我确认整稿，所有红词保留当前写法，直接生成正式 PDF。” |
| 有几个词需要改，还想再看一轮 | “L002-Q1 改为‘快门优先’，其他待核项先保留，给我第二轮 Word。” |
| 已经在 Word 里手动改好 | 保存文件后发送：“我已改好，以这个 Word 为准，其余全部确认，请导出 PDF。”如果另存过，附上最新文件路径。 |

全部确认后，智能体从你最后保存的 Word 生成**确认稿和正式 PDF**，移除校对红色标记与附表，核对各讲的目录跳转、书签、文字和逐页排版。已有的校对稿会保留，方便回查。

## 5. 中断后继续

保留课程目录中的 **`.srt-work`** 和最新 Word。工作目录里有逐讲原句、时间码、抽帧索引、章节底稿和校对版本记录。换模型或换聊天时，把课程目录和最新 Word 路径交给接手的智能体，并说明“从上次进度继续”或“只导出确认稿”。这样可以复用已完成的讲次和人工修改。

## 手动检查某一步

日常使用只需上面的聊天指令。要排查某一讲为什么没有匹配到视频，或单独查看某个时间点的课件，可以在 PowerShell 执行下面的命令。

```powershell
$env:PYTHONUTF8 = '1'
$repo = 'D:\skillhub\srt-to-manuscript'  # 换成第 1 步使用的仓库路径
$course = 'D:\课程\摄影入门'
$work = Join-Path $course '.srt-work'
python (Join-Path $repo 'scripts\prepare.py') $course $work
python (Join-Path $repo 'scripts\media.py') (Join-Path $course '01、认识曝光.mp4') (Join-Path $work 'media') --at 125
```

第一条 Python 命令写出 `manifest.json`，可检查讲次、字幕条数和视频候选。第二条提取第 125 秒（02:05）的画面。逐讲的 `chapter.json` 由模型结合文稿和视频证据编写；生成 Word、按编号处理反馈和导出 PDF 的完整命令见[脚本运行说明](references/workflow.md)。模型执行时遵循的规则见[技能说明](SKILL.md)。
