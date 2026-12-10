# 中英文 Word 排版

一个面向 Codex 的个人 skill。它可以从项目空白 Word 模板生成双语文档，将 LaTeX 转成 Word 中可编辑的公式，也可单独找出正文段距、插图或表格造成的分页留白。

### 安装

将仓库克隆到 Codex 技能目录下的 `bilingual-word-layout` 文件夹，然后在新的对话中调用。使用 Python 3.10 或更高版本安装依赖：

```shell
python -m pip install -r requirements.txt
```

含公式的文稿需要 Pandoc。如果系统中没有 `pandoc`，可运行 `python -m pip install pypandoc-binary`。使用 Windows 桌面 Word 渲染逐页图片还需 `python -m pip install PyMuPDF`。

### 使用

> 用 $bilingual-word-layout 把这份研究稿生成 Word。先用项目里的空白模板，保留正文和标题样式；分式和矩阵要能在 Word 里编辑。请检查插图前后的分页。

> 用 $bilingual-word-layout 检查第 3 页图前的半页空白，保留章标题另起页，输出修复副本。

技能入口见 [SKILL.md](SKILL.md)。脚本输入和字体示例见 [输入与字体](references/authoring.md)，留白定位和逐页渲染见 [分页诊断](references/pagination.md)。

安装 Pandoc 后，可在仓库根目录运行 `python -m unittest discover -s tests`，复测空白母版、可编辑分式和局部修复。测试使用临时生成的文档。

### 设计参考

主要参考是 [sgsss998/AI-Word-Skill 的中文说明](https://github.com/sgsss998/AI-Word-Skill/blob/main/README.zh-CN.md)。沿用其中从母版副本编辑、保留段落和字符级格式的做法。本仓库的模板发现、样式工具、公式转换和分页诊断脚本为本项目编写。

公式输入和分页选项可对照 [Microsoft Word 公式说明](https://support.microsoft.com/en-us/word/linear-format-equations-using-unicodemath-and-latex-in-word)、[Word 分页选项](https://support.microsoft.com/en-us/word/line-and-page-breaks) 与 [Pandoc 数学公式说明](https://pandoc.org/MANUAL.html#math)。
