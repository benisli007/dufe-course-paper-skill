# 东北财经大学课程化考核论文 Skill

按东财课程要求做选题、查证、分析、图表与 Word 排版，也可以在最新版 Word 上只调整字数。适用于论文形式课程考试和过程化考核。本项目是个人整理的非官方工具。**实测paperpass查重和AI率均在10%以下，知网查重接近0%。**

## 豆包工作、WorkBuddy、Codex｜发一条指令安装并使用

复制下面整段，发到你常用的 Agent 对话框。知道要写什么，就在最后一行加上需求；还没定题，直接发送即可。

```text
请帮我下载并安装东财课程论文技能 dufe-course-paper v0.1.0，装好后立即调用它处理我的论文任务，不要只给教程。已安装同版本就直接调用。
下载地址：https://github.com/benisli007/dufe-course-paper-skill-public/releases/download/v0.1.0/dufe-course-paper.zip
直接从公开地址下载，无需登录 GitHub。如果我附了同名 ZIP，优先用附件。若网络访问失败，请告诉我并让我附上 ZIP。安装前核对 SHA-256，不匹配就停止：
a06ea56aafdeaff667d6fca789da7849987309bb71bc5b6a0b81fa2da8b47dd9
请用当前客户端的技能安装功能安装完整包并确认能调用。仅在 Codex 中使用包内的 setup.command 或 setup.cmd 加 --install。不要覆盖已有的不同版本。若需要我手动确认，告诉我具体点哪里；不能安装时请说明原因，不要把下载成功当作已安装。
安装后请按技能里的 SKILL.md、模板和规范开始工作。缺少主题、字数或课程要求时一次问我，已提供的不用再问。
我的论文任务：
```

**给同学转发时**，直接转发上面这段指令即可。若对方的 Agent 无法访问 GitHub，可以再附上 [dufe-course-paper.zip](https://github.com/benisli007/dufe-course-paper-skill-public/releases/download/v0.1.0/dufe-course-paper.zip)。

**遇到需要确认或新开任务的提示**：不同客户端不一定允许 Agent 自行安装技能。[详细版指令](PROMPT.md) 包含豆包工作、WorkBuddy 的菜单位置和 Codex 的安装命令。安装成功后可直接说：“请调用 dufe-course-paper，按附件的课程要求帮我选题并开始写作。”

## Codex｜调用已安装的 Skill

> 请用 $dufe-course-paper 写一篇关于商业银行绿色信贷信息披露的课程论文。选一个具体指标，优先采用年报数据，个人信息留空。字数以我提供的课程要求为准。

> 请用 $dufe-course-paper 读附件选题单，选一个有一手材料、可做对照分析的题目，直接完成，不用中途问我。字数按老师或课程要求，老师只要求中文摘要。

> 请用 $dufe-course-paper 在我最新修改的 Word 上，把整份文档调整到老师指定的字数区间，其他不变。另存一份，告诉我修改前后的统计口径和字数。

只给主题也可以。字数**不设工作流默认值**：优先遵从老师、课程说明或选题单的要求；没有明确要求时，让使用者自行指定目标字数和统计口径，或请求 Skill 先提出建议。建议值必须标明是协商目标，不是校方统一标准。封面信息缺失时留白；成绩、签名和评语不代填。要先讨论时可以说“先问我三个关键问题”或“只给三个候选题，先别写”。

## Codex 安装｜不用 Git 或预装 Python

宿主需要能加载本地 Skill 并运行脚本。用浏览器下载 ZIP 并**全部解压**，打开包含 `SKILL.md` 的 `dufe-course-paper` 文件夹。[下载技能包](https://github.com/benisli007/dufe-course-paper-skill-public/releases/download/v0.1.0/dufe-course-paper.zip)首次建议联网，当前用户需要能写入自己的应用数据目录。

| 系统 | 安装动作 | 默认专用环境 |
| --- | --- | --- |
| Windows 64 位（x64 / ARM64） | 双击 `setup.cmd` | `%LOCALAPPDATA%\dufe-course-paper\venv` |
| macOS（Apple 芯片 / Intel） | 双击 `setup.command`，也可从该文件夹的终端执行 `bash setup.command` | `~/.local/share/dufe-course-paper/venv` |

安装成功后在 Codex 中新开会话，输入 `$dufe-course-paper`。若未列出，重启客户端。**不需要 Git、GitHub CLI、GitHub 登录或付费 Office 来生成 DOCX**；技能包可从公开发布页直接下载。系统阻止执行时，先确认来源和本机策略，不要关闭安全防护。

### 自动完成什么？

1. 检查用户级专用环境；如果已有可用版本，直接复用。首次配置若系统没有 `uv`，从 `astral-sh/uv` 的 GitHub Releases 下载匹配架构的固定版本，核验 SHA-256 后临时使用。由 `uv` 选择或下载 Python 3.12，在独立环境安装哈希锁定的 Word、图表与 PDF 依赖。基础安装不写系统 Python、不改全局 PATH。不向仓库上传作业。
2. 只把清单内的 Skill 文件安装到 `~/.codex/skills/dufe-course-paper`（Windows 为 `%USERPROFILE%\.codex\skills\dufe-course-paper`）。设置了 `CODEX_HOME` 时尊重该位置。相同版本可重跑，不自动覆盖不同版本；升级请先把旧目录移到 `skills` 外备份。若已手动复制 Skill，首次需要排版时也会调用 `--ensure`。同名 Skill 内容不同则默认保留原目录并停止。
3. 识别 LibreOffice 和中文字体。只做选题、大纲无需安装。**自动预排 PDF、回填目录页码和统计 LibreOffice 词数**需要 LibreOffice。未安装时可在交互安装中选 `Y`，或显式运行下面的 `--with-office`；仅在确认后调用已有的 WinGet / Homebrew。安装许可和系统权限由本人确认。没有包管理器时可自行安装 LibreOffice，或在 Word 中更新域、导出 PDF。字体需合法配置，脚本不分发商业字体。

### 可选命令

在解压后的 Skill 文件夹内运行，选用其中一条即可：

| 操作 | Windows PowerShell | macOS 终端 |
| --- | --- | --- |
| 仅检查，不下载 | `./setup.cmd --check` | `bash setup.command --check` |
| 只准备排版环境 | `./setup.cmd --ensure` | `bash setup.command --ensure` |
| 先备份再安全升级 | `./setup.cmd --upgrade` | `bash setup.command --upgrade` |
| 安装 Skill 和排版环境（非交互） | `./setup.cmd --install` | `bash setup.command --install` |
| 另行安装 LibreOffice | `./setup.cmd --with-office` | `bash setup.command --with-office` |

首次下载需能访问 GitHub 发布文件和 Python 包源；代理或机构网络拦截时按提示处理，不跳过哈希校验。环境就绪后，本地排版可离线运行，查找新文献和宿主模型服务另计。Word 与不同平台预览可能有字体或分页差异，提交前以要求的 Word 环境复核。

## 内容和自测

- [工作流程](dufe-course-paper/SKILL.md) · [规范对照表](dufe-course-paper/references/rules.md) · [两套系统的制作命令与检查说明](dufe-course-paper/references/production.md)
- [可编辑评定单](dufe-course-paper/assets/assessment.docx)：按所给空白表重排，首页含校徽及教师评语框。评分要求可选附末页。不含学生身份和真实作业。
- [演示数据](dufe-course-paper/assets/example.json)：仅用于排版自测。按制作说明将输入 `paper.json` 换成示例路径，在临时目录生成；短摘要、虚构来源和篇幅不足的提示是预期结果。不要把实际作业写进 Skill 目录。

校徽与表样仅用于指定课程材料，不代表校方认可。参考依据为所提供的《东北财经大学本科毕业论文写作规范》和《东北财经大学本科生论文形式课程考试成绩评定单》；课程另有更新要求时请附最新版。
