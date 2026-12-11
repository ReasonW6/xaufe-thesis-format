# xaufe-thesis-format

西安财经大学（西财）本科毕业论文（设计）格式排版工具。它是一个 [Agent Skill](https://agentskills.io)（`SKILL.md` + 脚本），装进任何支持 Agent Skills 的 AI 助手都能用，比如 Claude、Codex、Cursor、Gemini CLI、GitHub Copilot、OpenCode。不用 AI 也行：可以直接下载空白模板，或者自己跑脚本。

按学校《本科毕业论文（设计）撰写规范》，它可以：

- 把已有论文 .docx 的格式一次改对，并给出修改报告；
- 把文字内容（Markdown、对话里贴的文字）直接生成一份格式合规的完整论文；
- 给一份干净的空白模板；
- 单独做格式自检，列出不合规的地方。

规范里的数值都已经写进脚本，不靠 AI 凭印象调格式。格式参照学校的《撰写规范》、2027 届《论文封皮模板》和《毕设写作助手模板》，冲突时以规范为准。

## 安装

### 让 AI 助手帮你装（推荐）

把下面这句话发给你的 AI 助手（Claude Code、Codex、Cursor、Gemini CLI、Copilot、OpenCode 等能读写本机文件的都可以）：

```text
请帮我安装 skill：https://github.com/ReasonW6/xaufe-thesis-format
```

它会读到下面这一节，照着装好。

### 给 AI 助手的安装步骤

> 如果你是 AI 助手，用户让你安装这个 skill，请按下面做，做完把装好的路径告诉用户。

1. **选目录**：按你自己是哪个工具，选个人（用户级）skills 目录。

   | 工具 | 个人 skills 目录 |
   | --- | --- |
   | Claude Code | `~/.claude/skills/` |
   | Codex、Cursor、Gemini CLI、GitHub Copilot、OpenCode 等 | `~/.agents/skills/`（各家都读这个通用目录） |

   Windows 下 `~` 是 `%USERPROFILE%`。用户只想在某个项目里用，就换成项目里的 `.claude/skills/` 或 `.agents/skills/`。

2. **下载并解压**：安装包是 `https://github.com/ReasonW6/xaufe-thesis-format/releases/latest/download/xaufe-thesis-format.skill`，本质是一个 zip，里面是一个 `xaufe-thesis-format/` 文件夹。解压到上一步的目录，最终路径应当是 `<skills 目录>/xaufe-thesis-format/SKILL.md`，不要多套一层目录。

   macOS / Linux：

   ```bash
   DIR=~/.agents/skills   # Claude Code 改成 ~/.claude/skills
   mkdir -p "$DIR"
   curl -L -o /tmp/xaufe-thesis-format.zip https://github.com/ReasonW6/xaufe-thesis-format/releases/latest/download/xaufe-thesis-format.skill
   unzip -o /tmp/xaufe-thesis-format.zip -d "$DIR"
   ```

   Windows PowerShell：

   ```powershell
   $dir = "$env:USERPROFILE\.agents\skills"   # Claude Code 改成 "$env:USERPROFILE\.claude\skills"
   New-Item -ItemType Directory -Force $dir | Out-Null
   Invoke-WebRequest https://github.com/ReasonW6/xaufe-thesis-format/releases/latest/download/xaufe-thesis-format.skill -OutFile "$env:TEMP\xaufe-thesis-format.zip"
   Expand-Archive "$env:TEMP\xaufe-thesis-format.zip" -DestinationPath $dir -Force
   ```

   装了 Node.js 的话，也可以用 `npx skills add ReasonW6/xaufe-thesis-format`（[skills CLI](https://github.com/vercel-labs/skills)，会按当前工具放到对的目录）。

3. **装依赖**：`python -m pip install python-docx lxml pymupdf`（`pymupdf` 可选，用于预览图和 PDF 自检）。
4. **检查**：运行 `python <skills 目录>/xaufe-thesis-format/scripts/check_format.py --help`，能打印帮助就说明脚本可用。
5. **告诉用户**：装在了哪里；需要重开 AI 助手（或开一个新会话），skill 才会被加载。

### Claude 网页版 / 桌面端

1. 从 [Releases](https://github.com/ReasonW6/xaufe-thesis-format/releases) 下载最新的 `xaufe-thesis-format.skill`。
2. 确认设置里的“代码执行和文件创建”已打开（skill 要靠它跑脚本）。
3. 在 Skills 设置里选择上传 skill，把 `.skill` 文件拖进去，然后在技能列表里把它打开。

### 不用 AI

- **空白模板**：下载 [西财本科毕业论文模板](https://github.com/ReasonW6/xaufe-thesis-format/releases/latest/download/xaufe-thesis-template.docx)（`xaufe-thesis-template.docx`），直接在 Word 里写。新段落用“论文正文”样式，标题用“标题 1 / 2 / 3”，图题表题用“题注”；写完在目录上右键 →“更新域”→“更新整个目录”。
- **自己跑脚本**：见下面的“怎么用”。

## 运行依赖

- Python 3，以及 `python-docx`、`lxml`（必需）。
- `pymupdf` 或 `pypdfium2`，二选一（可选）：用于预览图、PDF 自检和奇数页补页，没有时会跳过并提示。
- Microsoft Word（Windows，可选，推荐）：用它更新目录页码、导出 PDF、给跨页表格加“续表”。没有 Word 时用 LibreOffice 排版、算出目录页码写进 docx。两样都没有时，目录是占位文字，需要用 Word 打开后选“更新域”。

## 怎么用

装好后直接用中文跟 AI 助手说就行，不用提“skill”两个字，例如：

- “帮我把这篇论文按西财的格式改一下” + 上传 .docx
- “老师说我格式不对，帮我查查哪里不合规”（只检查、不改文件）
- “这是我的论文内容，帮我排成一份完整的毕业论文” + 贴文字或 Markdown
- “给我一份西财毕业论文的空白模板”

AI 助手会选对流程、跑脚本、看成品，再把结果和需要你手动处理的地方（比如独创性声明要本人签名）告诉你。

也可以自己跑脚本：

```bash
cd <skills 目录>/xaufe-thesis-format/scripts
python fix_thesis.py 论文.docx -o 论文-已排版.docx      # 修正已有论文
python build_thesis.py 内容.md -o 论文.docx             # 从内容生成（写法见 references/content-format.md）
python word_tools.py refresh 论文.docx --pad-odd        # 生成目录页码、各部分从奇数页开始、跨页表格加续表
python check_format.py 论文.docx                        # 格式自检
```

## 能处理什么

- **页面**：纸张、页边距、页眉页脚、分节页码（摘要用罗马数字，目录、正文各自从 1 起）、目录和正文从奇数页开始。
- **文字**：各级标题字体字号、正文、行距、段前段后、中英文字体。
- **结构**：封面（按 2027 届封皮模板的版式；修正已有论文时把旧封面换成这个版式，内容照搬）、独创性及知识产权声明、中英文摘要和关键词、自动目录、正文三级标题编号、参考文献、附录、致谢。
- **图表**：图题表题的位置和全文顺序编号（正文引用同步改）、三线表、脚注。跨页的长表格自动拆开，下一页加“续表N”并重复表头。
- **公式**：一律用 Word 原生公式（可以在 Word 里直接编辑），居中，编号（n）靠右。从内容生成时用 LaTeX 写公式；修正已有论文时，打成文字的公式会转成 Word 公式。按规范，变量用斜体，微分号 d、圆周率 π、自然底数 e、转置 T 用正体。
- **原稿里的“疑难杂症”**：
  - 修订痕迹：全部接受（等同 Word 里的“接受所有修订”，报告里会写明）。
  - 尾注：改成脚注。
  - 横向页：统一为纵向，宽表格、宽图按比例缩到版心宽度。
  - 正文里的浮动文本框：模板里的格式说明框删掉，有内容的放回正文。
- **自检**：独立的检查脚本，列出仍不合规的地方。

`examples/` 里有一份样例论文和它的 PDF 预览（在 Microsoft Word 中排版、逐页核对过）。

## 环境差异

- **用 Word 的效果最好**：目录页码、奇数页补页、续表都按 Word 的真实排版计算。没有 Word 时用 LibreOffice 估算，偶尔和 Word 差一两行，打印前翻一下目录和右手页。续表需要 Word；没有 Word 时，跨页表格会由 Word / WPS 自动在下一页重复表头，但不会加“续表N”字样。
- **MathType 公式**：MathType 对象原样保留，不转换；它本身也是公式，规范不要求改。
- **修订痕迹**：默认全部接受。原稿里有还没看过的修改建议（比如老师的批改）时，加 `--keep-revisions` 保留修订，自己在 Word 里逐条处理。
- **封面**：修正时默认换成新版式。封面上有模板没有的项（学院、专业班级、英文题目等）时不换，报告里会提醒；想保留原封面加 `--keep-cover`。

## 目录结构

```
xaufe-thesis-format/
├── SKILL.md            # skill 说明（AI 助手读这个）
├── scripts/            # 格式引擎、修正、生成、自检、公式转换、Word/LibreOffice 工具
├── references/         # 规范要点、规范原文、内容写法
└── assets/             # 空白模板、校徽、示例内容
examples/               # 样例论文和 PDF 预览
```
