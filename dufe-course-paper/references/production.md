# 从证据到交稿

## 一、研究底稿

在作业目录建 `sources.csv` 或等价表格，建议列：`文献ID、实际阅读的题名、著者、发表/披露时间、适用期、原始URL/DOI或本地文件名、页码/表/条、摘录或数据、单位与范围、计算步骤、支持哪一句、限制、核验日`。不用公开私人附件。文中写可核对的来源，不能只写「资料来源：网络」。

**怎么选切口。** 例如题目只给“绩效考核”，可以问“同一批业务按办结量和到期受理量分别计算达标率，排序会不会变？”先检查是否能取得分子、两类分母、期限与批次。缺失关键分母时，不强做排序；可改成对两份公开考核办法的指标激励比较，把条件写清。这里是选题方法演示，不是事实结论。

- 案例：复核年报附注、监管文件与披露更正；写清合并/母公司、当期/累计、币种、重述、期初期末。不要用报表差额倒推未披露的交易、纳税申报或管理动机。
- 制度：先列适用主体、时点、条件、例外和法律效果；把适用期版本与业务事实对应。情景测算写「假设」并注明依据；禁止把估算写成实际发生。
- 实证/调查：记录样本来源、缺失处理、选择偏差和复算方法；没有原始采集记录，不编问卷、访谈或回归结果。非量化主题可用条款对照表、证据矩阵或流程图，不为图表数伪造数据。
- 分析至少做一次反向检查：总量与分项、变动与期初期末、分子分母与单位、百分比与百分点、同口径重新估计。图、表、正文和摘要共用一份底稿；结果有尾差先查精度。把「相关」「与该解释一致」「足以证明」分开。

## 二、运行方式

脚本只排版和检查，不替代查证与写作。`S` 为本次加载的实际 Skill 根目录，以下以默认路径举例。在新建的本次作业目录运行，把 `PY` 指向 `--ensure` 实际输出的解释器。未配置 LibreOffice 时不加 `--render`、`--office-count`，只做结构检查；`--pdf` 和 `--preview` 配对时可直接使用另行导出的同版 PDF。

**Windows（PowerShell）：**

```powershell
$S = Join-Path $HOME '.codex\skills\dufe-course-paper'
& "$S\setup.cmd" --ensure
if ($LASTEXITCODE -ne 0) { throw '环境未准备好，请查看上方原因' }
$PY = Join-Path $env:LOCALAPPDATA 'dufe-course-paper\venv\Scripts\python.exe'
& $PY -X utf8 "$S\scripts\paper.py" paper.json paper-v1.docx --render
if ($LASTEXITCODE -ne 0) { throw '请先检查排版错误' }
& $PY -X utf8 "$S\scripts\review.py" paper-v1.docx --pdf paper-v1.pdf --preview check-v1 --office-count --scope body
```

**macOS（终端）：**

```sh
S="${CODEX_HOME:-$HOME/.codex}/skills/dufe-course-paper"
bash "$S/setup.command" --ensure
PY="${DUFE_HOME:-$HOME/.local/share/dufe-course-paper}/venv/bin/python"
"$PY" "$S/scripts/paper.py" paper.json paper-v1.docx --render
"$PY" "$S/scripts/review.py" paper-v1.docx --pdf paper-v1.pdf --preview check-v1 --office-count --scope body
```

**安装和诊断。** 默认双击入口会在用户目录准备依赖并安装 Skill。若老师或用户明确给出字数区间，在命令末尾加 `--target MIN MAX`；未指定时不要添加该参数。`--ensure` 只准备或复用专用环境；`--check` 只检查，不下载；`--upgrade` 将旧 Skill 移到 `CODEX_HOME/skill-backups` 后安装新版本，绝不删除旧内容；`--with-office` 明确请求通过已安装的 WinGet 或 Homebrew 加装 LibreOffice。读取失败或哈希不符就停，不换不可信源。自动安装使用带校验值的 `requirements.lock`；已有符合 `requirements.txt` 的专用环境也能用。仅在用户允许时下载。Windows 识别常见 `Program Files` 及用户级安装；可以用 `DUFE_SOFFICE` 指向程序文件，`DUFE_FONT` 指向合法使用的中文字体。`CODEX_HOME` 和 `DUFE_HOME` 可分别指定应用目录与运行环境目录（绝对路径）。

`--scope full` 表示全稿；按本次任务改区间。每次改稿改版本号，脚本拒绝覆盖已有文档或检查目录。`--render` 需要 LibreOffice（`soffice`）和 PyMuPDF，按实际 PDF 书签及页脚回填 Word 目录的 PAGEREF，复排至稳定，并输出同名 PDF。`--office-count` 使用 LibreOffice 另存临时 ODT 读取词数，不会改原稿。`--preview` 输出各页 PNG 和 `review.json`。第三方 Word 来稿的正文书签可能不存在，应在副本中人工确定段落范围再统计。只读检查可直接运行 `review.py 文件.docx`。

无渲染环境时，去掉 `--render` 生成带目录域的 Word，**目录缓存的问号不是可交付页码**。在 Word 中全选、更新域、另存并导出 PDF 核对。编辑后页码可更新，标题改名或增删需同步修改目录文字和书签或重新生成；不要把脚本目录误作自动收集新标题的 TOC。缺依赖见 `requirements.txt`，装在独立环境而非全局。缺字体优先用已授权的中文字体；Mac 预览允许宋体族等替代，检查实际 PDF 字体，不承诺与 Windows Word 同版。

## 三、输入格式

对照 `assets/example.json` 组装 UTF-8 JSON。样例故意短且含虚构数据，预期触发检查提示。请清空所有示例内容后再制稿。不要直接把用户现有论文转成此格式重建。

- `title` 主标题，`subtitle` 可省，自动加破折号；`cover` 的 `course/course_id/name/student_id/major/grade` 均可留空，编号一律字符串以保留前导零。`even_header` 可改正文偶页页眉。模板 `assets/assessment.docx` 是由指定空白评定单重排的两页可编辑 Word，包含校徽、评语框、评分背页；脚本依赖其段落位置，不替换成任意文件。
- `abstract` 字符串、`keywords` 数组必填；`abstract_en` 和 `keywords_en` 配对。`body` 为有序段块数组，每块只有一种主类型；`h1` 与 `h2` 给不含序号的标题。`p` 给一个段落，`note` 在段尾插入原生脚注，`keep: true` 与下段同页，`flush: true` 顶格写公式说明。`formula` 给可线性书写的公式，不解析 LaTeX；复杂表达式另写原生 OMML。
- `references` 每项含唯一 `id`、正文显示用 `author`、`year`、完整且不带序号的 `entry`、底稿定位 `locator`。外文加 `foreign: true`。`locator` 用来备查，不会自动印在论文中，必要的地址、题名和日期要写进 `entry`。正文 `p` 中的 `[[abc]]` 输出「（著者，年份）」，`[[abc:n]]` 输出「著者（年份）」。只在正文段落用此标记；手写引文不能替代标记。文献缺失、重复、未在正文标引将中止。自动匹配不证明文献真实，须回读原文。
- `table` 表题；`unit`、`headers`、`rows`、`source` 必备；`widths` 是各列相对宽度，`accounting: true` 加粗上下线。`figure` 图名；填 `source`，再选 `file`（同项目内相对路径的 PNG/JPEG）或 `chart`。来源字段不用重复「资料来源：」。表前或图前紧邻的 `p` 必须含实际编号如「表1」「图1」。
- 内置 `chart` 支持单序列 `bar`（竖柱）、`line`（有序折线），2–12 个标签、等长有限数数组、单位、显示小数位数。标为 `%` 的 81 表示 81%，不自动乘 100。设 `DUFE_FONT` 指向可用中文字体文件；字体集合用 `DUFE_FONT_INDEX` 选字面。缺失值、双序列、特殊轴、流程图等另行绘制，导出宽约 2 000 像素以上的横图，校验刻度与标签。所有图片应有使用依据。
- `appendix` 可含段落、表、图和公式，编号续正文；`afterword` 是可用换行分段的字符串；`include_rubric: true` 才在末页附成绩评定要求。后两者按任务确定。

## 四、最后一轮检查

1. **读论点**：每个主要结论能指回原始材料或明确演算；摘要不新增结论；复核替代解释和适用边界；删空泛套话。逐条确认作者年份与文献、图表来源与页码。
2. **核字数**：正文纯段落不含标题、摘要、表格、公式、图注、脚注、附录、参考文献等；另报全文软件词数。纯汉字、非空字符和估算字数不是 Word 词数。目标若指定 Word，以 Word 实测为准；估计值不冒充实测。脚本给提示而不是合规证书。
3. **看每页**：核封面校徽、题目下划线、签字栏是否留在首页，摘要是否从第 2 页开始；核中文字体、行距、文武线、奇偶页、目录跳转及页码重启。放大看表格跨页、图题与图形分离、遮挡、脚注圈码、乱码、孤行、来源和空白页。先缩短标题、重新分配段落或拆表，不靠压缩正文字体和页边距消除溢出。
4. **回归**：修改后重跑，交付与预览同版。只交所需成果，删除测试语、占位和未核声明式结论；真正未完成的部分另列在交付说明，不隐瞒。注意文档属性、修订痕迹和个人资料，未经授权不外传。

## 五、局部修订（不重建文档）

以下示例为 shell 命令；Windows PowerShell 使用 `& $PY -X utf8 "$S\scripts\revise.py"` 作为命令开头，其余参数不变。用 `"$PY" "$S/scripts/revise.py" 最新稿.docx --list` 在本地查看顶层段号，勿分享含个人信息的列表。以 **1 起始且包括空段**，不数表格内部段落。对授权范围内的纯文字段制作 `changes.json`，如 `[{"paragraph": 38, "old": "在这一过程当中", "new": "在此过程中"}]`，按实际文件替换示例段号及内容。执行 `"$PY" "$S/scripts/revise.py" 最新稿.docx --changes changes.json --out 修订版.docx`。每段限一次、原文须唯一匹配，不跨多种字符样式；拒绝覆盖、书签、超链接、脚注与复杂元素。此工具不自行判断该段是否可改，不要选择封面、题名、标题、目录或文献等受保护部分。仅修改文档主 XML 中选定文字，其他部件按原内容写回。**不会重算分页和目录**，交付前必须使用 Word 更新域、检查保护内容并重新渲染。
