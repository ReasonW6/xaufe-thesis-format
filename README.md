# xaufe-thesis-format

西安财经大学（西财）本科毕业论文（设计）格式排版 skill，给 Claude 和 Claude Code 用。

按学校《本科毕业论文（设计）撰写规范》，它可以：

- 把已有论文 .docx 的格式一次改对，并给出修改报告；
- 把文字内容（Markdown、对话里贴的文字）直接生成一份格式合规的完整论文；
- 给一份干净的空白模板。

规范里的数值都已写进脚本，不靠 AI 凭印象调格式。规范和学校 Word 模板不一致的地方，以规范为准。

## 安装

安装包就是 [Releases](https://github.com/ReasonW6/xaufe-thesis-format/releases) 里的 `xaufe-thesis-format.skill`（本质是一个 zip，里面是 `xaufe-thesis-format/` 文件夹）。

### 方式一：自己装

**Claude 网页版 / 桌面端**

1. 下载最新版的 `xaufe-thesis-format.skill`。
2. 确认 设置 → 功能（Capabilities）里的「代码执行和文件创建」已打开（skill 要靠它跑脚本）。
3. 打开 claude.ai 侧边栏的「Plugins」（或「Customize → Skills」），点「Add」/「+」→「Upload skill」（菜单里没有就选「Upload plugin」），把 `.skill` 文件拖进去。
4. 在技能列表里把 xaufe-thesis-format 打开。

用同一个账号登录的 Claude Code（v2.1.273 及以上）会自动同步这个 skill，不用再装一遍。

**Claude Code（本地手动装）**

把安装包解压到个人 skills 目录，最终路径是 `~/.claude/skills/xaufe-thesis-format/SKILL.md`。

macOS / Linux：

```bash
mkdir -p ~/.claude/skills
curl -L -o /tmp/xaufe-thesis-format.skill https://github.com/ReasonW6/xaufe-thesis-format/releases/latest/download/xaufe-thesis-format.skill
unzip -o /tmp/xaufe-thesis-format.skill -d ~/.claude/skills/
```

Windows PowerShell：

```powershell
$dst = "$env:USERPROFILE\.claude\skills"
New-Item -ItemType Directory -Force $dst | Out-Null
Invoke-WebRequest https://github.com/ReasonW6/xaufe-thesis-format/releases/latest/download/xaufe-thesis-format.skill -OutFile "$env:TEMP\xaufe-thesis-format.zip"
Expand-Archive "$env:TEMP\xaufe-thesis-format.zip" -DestinationPath $dst -Force
```

装好后重开 Claude Code，输入 `/skills` 能看到 xaufe-thesis-format 就成了。只想在某个项目里用，就解压到那个项目的 `.claude/skills/` 下。

### 方式二：让 agent 帮你装

把下面这段话原样发给 Claude Code（或其他能读 `~/.claude/skills` 的 agent）：

```text
请帮我安装 Claude skill「xaufe-thesis-format」：
1. 从 https://github.com/ReasonW6/xaufe-thesis-format/releases/latest/download/xaufe-thesis-format.skill 下载安装包（它是 zip 格式）。
2. 解压到我的个人 skills 目录 ~/.claude/skills/（Windows 是 %USERPROFILE%\.claude\skills\），解压后应当是 ~/.claude/skills/xaufe-thesis-format/SKILL.md，不要多套一层目录。
3. 检查 Python 3 能否 import docx，不能的话 pip install python-docx。
4. 告诉我装好的路径，并提醒我重开 Claude Code 后用 /skills 确认。
```

### 运行依赖

- Python 3 + `python-docx`（必需）。
- `pymupdf` 或 `pypdfium2` 二选一（可选）：用于预览图、PDF 自检和奇数页补页，没有时会跳过并提示。
- Windows 装了 Word 时，用 Word 更新目录页码、导出 PDF；没有 Word 时用 LibreOffice 排版算出目录页码写进 docx。两样都没有时，目录是占位文字，需要用 Word 打开时选「更新域」。

## 怎么用

装好后直接用中文跟 Claude 说就行，不用提「skill」两个字，例如：

- 「帮我把这篇论文按西财的格式改一下」+ 上传 .docx
- 「老师说我格式不对，帮我查查哪里不合规」（只检查、不改文件）
- 「这是我的论文内容，帮我排成一份完整的毕业论文」+ 贴文字或 Markdown
- 「给我一份西财毕业论文的空白模板」

Claude 会选对流程、跑脚本、看成品，再把结果和需要你手动处理的地方（比如独创性声明要本人签名）告诉你。

也可以自己跑脚本：

```bash
cd ~/.claude/skills/xaufe-thesis-format/scripts
python fix_thesis.py 论文.docx -o 论文-已排版.docx      # 修正已有论文
python build_thesis.py 内容.md -o 论文.docx             # 从内容生成（写法见 references/content-format.md）
python word_tools.py refresh 论文.docx --pad-odd        # 生成目录页码、各部分从奇数页开始
python check_format.py 论文.docx                        # 格式自检
```

## 能处理什么

- 页面：纸张、页边距、页眉页脚、分节页码（前置部分罗马数字、正文阿拉伯数字）、各部分从奇数页开始。
- 文字：各级标题字体字号、正文、行距、段前段后、中英文字体。
- 结构：封面、独创性及知识产权声明、中英文摘要和关键词、自动目录、正文三级标题编号、参考文献、附录、致谢。
- 图表：图题表题位置和按章编号（正文引用同步改）、三线表、脚注。
- 自检：独立的检查脚本，列出仍不合规的地方。

`examples/` 里有一份用示例内容生成的样例论文和它的 PDF 预览。

## 已知限制

- 成品没有在真正的 Microsoft Word 里逐页核对过。没有 Word 时用 LibreOffice 算页码，和 Word 的排版偶尔差一两行，打印前请翻一下目录和右手页。
- 跨页的长表格不会自动加「续表」。
- 公式只会以纯文字占位，需要在 Word 里用公式编辑器重新录入。
- 修订痕迹、尾注、横向页、浮动文本框只提示，不自动处理。

## 目录结构

```
xaufe-thesis-format/
├── SKILL.md            # skill 说明（Claude 读这个）
├── scripts/            # 格式引擎、修正、生成、自检、Word/LibreOffice 工具
├── references/         # 规范要点、规范原文、内容写法
└── assets/             # 学校模板、校徽、示例内容
examples/               # 样例论文和 PDF 预览
```
