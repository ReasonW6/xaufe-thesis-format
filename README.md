# xaufe-thesis-format

西安财经大学（西财）本科毕业论文（设计）格式排版工具。它是一个 [Agent Skill](https://agentskills.io)（`SKILL.md` + 脚本），装进任何支持 Agent Skills 的 AI 助手都能用，比如 Claude、Codex、Cursor、Gemini CLI、GitHub Copilot、OpenCode。不用 AI 也行：可以直接下载空白模板，或者自己跑脚本。

按学校《本科毕业论文（设计）撰写规范》，它可以：

- 把已有论文 .docx 的格式一次改对，并给出修改报告；
- 把文字内容（Markdown、对话里贴的文字）直接生成一份格式合规的完整论文；
- 给一份干净的空白模板；
- 单独做格式自检，列出不合规的地方。

规范里的数值都已经写进脚本，不靠 AI 凭印象调格式。格式参照学校的《撰写规范》、2027 届《论文封皮模板》和《毕设写作助手模板》，冲突时以规范为准。

## 安装

### 让 AI 助手装

把这句话发给你的 AI 助手（Claude Code、Codex、Cursor、Gemini CLI 等）：

```text
请帮我安装 skill：https://github.com/ReasonW6/xaufe-thesis-format
```

### 自己装

1. **下载安装包**：从 [Releases](https://github.com/ReasonW6/xaufe-thesis-format/releases/latest) 下载 `xaufe-thesis-format.skill`。它其实是一个 zip，改不改后缀都能解压。
2. **解压到 skills 目录**：解压后得到一个 `xaufe-thesis-format` 文件夹，把它整个放进你所用工具的 skills 目录：

   | 工具 | skills 目录 |
   | --- | --- |
   | Claude Code | `~/.claude/skills/` |
   | Codex、Cursor、Gemini CLI、GitHub Copilot、OpenCode 等 | `~/.agents/skills/` |

   `~` 是用户目录，Windows 上就是 `C:\Users\你的用户名`。放好后应当能看到 `skills 目录/xaufe-thesis-format/SKILL.md`；如果中间多了一层文件夹（比如 `xaufe-thesis-format/xaufe-thesis-format/SKILL.md`），把里面那层挪出来。
3. **装 Python 依赖**：需要 Python 3，在终端里运行：

   ```bash
   python -m pip install python-docx lxml pypdfium2 pillow
   ```

   `pypdfium2`、`pillow` 是可选的（预览图、PDF 自检、奇数页补页用）。也可以在你放论文的文件夹里运行 `python <skills 目录>/xaufe-thesis-format/scripts/check_env.py`：它会检查环境，缺的依赖装进这个文件夹下的 `.xaufe-deps`，不动系统 Python，系统里已经装好的包照常优先用。AI 助手每次开工前也会先跑一遍它。

4. **检查**：运行下面的命令，能打印出帮助说明就装好了：

   ```bash
   python ~/.agents/skills/xaufe-thesis-format/scripts/check_format.py --help
   ```

   （路径换成你实际放的位置。）
5. **重开 AI 助手**（或新开一个会话），skill 才会被加载。

### 不用 AI

- **空白模板**：下载 [西财本科毕业论文模板](https://github.com/ReasonW6/xaufe-thesis-format/releases/latest/download/xaufe-thesis-template.docx)，直接在 Word 里写。新段落用“论文正文”样式，标题用“标题 1 / 2 / 3”，图题表题用“题注”；写完在目录上右键 →“更新域”→“更新整个目录”。
- **自己跑脚本**：见下面的“怎么用”。

## 运行依赖

- Python 3，以及 `python-docx`、`lxml`（必需）。
- PDF 库 `pypdfium2` 或 `pymupdf`，二选一（可选）：用于 PDF 自检和奇数页补页；生成预览图还要 `pillow`。没有时会跳过并提示。推荐 `pypdfium2`：新版 `pymupdf` 会连带装上几百 MB 的依赖。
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
- **图表**：图题表题的位置和全文顺序编号（正文引用同步改）、三线表、脚注。列宽让表头或单元格多折了行时，按内容重新分配。跨页的长表格自动拆开，下一页加“续表N”并重复表头。
- **公式**：一律用 Word 原生公式（可以在 Word 里直接编辑），居中，编号（n）靠右。从内容生成时用 LaTeX 写公式；修正已有论文时，打成文字的公式会转成 Word 公式，和公式挤在一起的编号会移到右边，正文里写成正体的变量会改成斜体（只改有把握的）。按规范，公式的字母、数字和正文同字体（Times New Roman），变量用斜体，微分号 d、圆周率 π、自然底数 e、转置 T 用正体。
- **原稿里的“疑难杂症”**：
  - 修订痕迹：全部接受（等同 Word 里的“接受所有修订”，报告里会写明）。
  - 尾注：改成脚注。
  - 横向页：统一为纵向，宽表格、宽图按比例缩到版心宽度。
  - 程序代码：不管原来是什么字体，都排成小四宋体、固定值 20 磅（规范对正文和附录的要求），缩进照原样。
  - 正文里的浮动文本框：模板里的格式说明框删掉，有内容的放回正文。
- **自检**：独立的检查脚本，列出仍不合规的地方。

`examples/` 里有一份样例论文和它的 PDF 预览（在 Microsoft Word 中排版、逐页核对过），`examples/源稿/` 是生成它的 Markdown 内容，可以用 `build_thesis.py` 重新生成。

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
examples/               # 样例论文、PDF 预览和它的 Markdown 源稿
```
