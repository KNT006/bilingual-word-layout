# 中英文 Word 排版

[English](README.en.md) · [下载发行版](https://github.com/KNT006/bilingual-word-layout/releases/latest) · [换机与 AI 交接记录](PROJECT_MEMORY.md) · [MIT 许可证](LICENSE)

把 Markdown 或 JSON 稿件写入项目的空白 Word 母版，沿用中西文字体、段距、页边距和页码，把 LaTeX 公式存成可编辑的 Word 公式。也可以单独检查已有 DOCX，定位图前留白、标题变蓝、页眉重复或装饰点过多的原因。工具在本机处理文件，可独立运行，也可作为 Codex 技能使用。

## 生成第一份文档

需要 Python 3.10 或以上版本。下载发行版并解压，或从 GitHub 克隆。在项目根目录打开终端，运行：

```shell
python -m pip install ".[pandoc]"
word-layout doctor
word-layout build --input examples/quickstart.md --output example.docx --profile zh
```

打开 `example.docx`，双击公式即可编辑。机器已有 Pandoc 时，运行 `python -m pip install .` 即可。只处理普通 JSON 文稿、检查格式或校读措辞也可用基础安装，试跑 `word-layout build --input examples/plain.json --output plain.docx`。可在 Python 虚拟环境中安装；若终端提示找不到 `word-layout`，先激活安装时使用的虚拟环境。

也可以使用 `python -m bilingual_word_layout` 代替 `word-layout`，例如 `python -m bilingual_word_layout doctor`。发行包中的源码采用 MIT 许可证；单独安装的 Pandoc、LibreOffice、字体及 Python 依赖沿用各自许可证。

## 用自己的模板

```shell
word-layout build --input paper.md --template "模板/学院空白模板.dotx" --output 投稿稿.docx
```

模板也可以放在项目的 `templates/` 或 `模板/` 目录，使用 `--project-dir` 指向该项目即可自动发现。多个候选会列出路径供选择。已有封面或预填内容的母版可在副本中用独占一段的 `{{CONTENT}}` 指定正文插入位置。JSON 输入支持自定义正文、标题、题注与公式样式的名称映射。

无母版时，中文研究稿使用 A4，英文研究稿使用 Letter。正文和标题默认黑色，页眉页脚留空。项目或用户规定的字体、颜色、页码及印刷分节优先。普通文字中有语义的间隔号和公式乘点会保留。

## 在 Codex 里使用

把解压后的 `bilingual-word-layout` 文件夹放进 Codex 的个人 `skills` 目录，确认能直接看到 `bilingual-word-layout/SKILL.md`。默认目录是 `~/.codex/skills`，设置了 `CODEX_HOME` 时使用其下的 `skills`。在技能目录内安装上述依赖，用安装依赖的同一 Python 运行脚本。新对话中可直接说：

> 用 $bilingual-word-layout 按项目母版生成中英文 Word。保留页码、字体和公式，检查图前分页。去掉空泛的防御性说明，保留研究局限。

本项目自带中英文行文检查。另装 Humanizer 等工具后可按需配合，原项目版本与用途见 [写作技能调研](references/upstreams.md)。

## 常用检查

| 任务 | 命令 |
| --- | --- |
| 找到图前大块留白的可能成因 | `word-layout layout paper.docx --json` |
| 查正文样式、颜色和直接格式 | `word-layout styles paper.docx --style-id Normal --json` |
| 在新副本中将指定样式设为黑色 | `word-layout styles paper.docx --style-id Heading1 --color 000000 --output headings.docx` |
| 核对页眉、页脚和手打圆点 | `word-layout decorations paper.docx --template blank.docx` |
| 找中英文套话、含糊归因或过度限定 | `word-layout review paper.docx --json` |
| 导出 PDF 和逐页图片 | `word-layout render paper.docx --out-dir preview` |

渲染需要本机 LibreOffice 和 `python -m pip install ".[render]"`。Windows 也可使用桌面 Word，运行 `./scripts/render_word.ps1 -InputDocx paper.docx -OutDir preview`。文字检查只提示需要复读的句子；分页问题请结合目标 Word 或 LibreOffice 的逐页效果判断。

[输入与模板](references/authoring.md) · [分页排查](references/pagination.md) · [中英文改稿](references/editorial.md) · [参与开发](CONTRIBUTING.md)

主要设计参考为 [AI-Word-Skill](https://github.com/sgsss998/AI-Word-Skill)，特别是保留母版中段落与字符级格式的做法。项目自行实现模板生成、样式检查、公式转换与分页工具。
