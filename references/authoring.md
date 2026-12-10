# 输入、字体与学术预设

### 从 Markdown 开始

`word-layout build --input paper.md --template blank.dotx --output paper.docx` 使用 Pandoc 解析 Markdown，然后在母版中写入相应的 Word 元素。开头唯一的一级标题成为题名，下一级成为 Word 一级标题。支持普通段落、粗体、斜体、单层列表、独立一行的本地图片、简单管道表格及行内和独立公式。图片路径相对于 Markdown 文件，替代文字用作题注。正文里的外部链接、脚注、原始 HTML、代码块和复杂表格等未实现语法会报错；需要这些结构时，可在母版或成稿中编辑。

Markdown 要使用项目自定义样式时，可传 `--style-map styles.json`，例如将文件内容设为 `{"body":"实验正文","heading1":"实验小节","caption":"图题"}`。简单示例见 [校准札记](../examples/quickstart.md)。不使用 Pandoc 时，可从[纯文本 JSON 示例](../examples/plain.json)开始。

### 模板选择

`--template 文件.docx` 或 `--template 文件.dotx` 可直接指定母版。自动发现时，`--project-dir` 目录内的 `template/`、`templates/`、`模板/` 会递归查找两种格式。项目根目录也会识别 DOTX 和文件名明确含“模板”“空白”或 template 等标记的 DOCX。母版在其他目录时，把项目说明中的具体路径传给 `--template`。输出请放到模板目录外，避免将生成的文稿当成下次的候选模板。

母版为空时，可使用空正文段落自带的样式和直接字体、段距。母版有预填内容时，在副本的插入区域放置独占一段的 `{{CONTENT}}`，保留其他段、页眉、页脚、分节和字段。需要分别填写多个字段、表格单元格或内容控件时，按 [SKILL.md](../SKILL.md) 在对应位置编辑。整个文件经过签名、启用宏或限制编辑时，选择适合该文件的 Word 编辑流程。

### 可运行的最小输入

把以下 JSON 保存为 UTF-8 编码的 `content.json`。公式使用 LaTeX 内容本身；JSON 字符串中的反斜杠写成两个反斜杠。

```json
{
  "profile": "zh",
  "blocks": [
    {"type": "title", "text": "重复测量的均值"},
    {"type": "heading", "level": 1, "text": "估计方法"},
    {"type": "paragraph", "runs": ["对 ", {"math": "n"}, " 次等权观测取平均值。"]},
    {"type": "equation", "latex": "\\bar{x}=\\frac{1}{n}\\sum_{i=1}^{n}x_i"},
    {"type": "paragraph", "text": "Each observation receives the same weight."}
  ]
}
```

| 输入 | 用法 |
| --- | --- |
| `table` | 纯文本规则数据表，例如 `{"type":"table","headers":["样本","误差"],"rows":[["A","0.42 mV"]],"alignments":["left","right"]}`。指定 `style` 可沿用母版中的表格样式。表头可在下页重复；合并格和含多段内容的单元格需在 Word 中处理 |
| `title`、`heading`、`paragraph` | 提供 `text` 或 `runs`。行内公式片段写作 `{"math":"x_i"}`。标题层级 `level` 为 1 至 9 |
| `equation` | 提供 `latex`。输入由 Pandoc 转换，原生 OMML 节点被放入目标段落。宏转换失败时命令会报错 |
| `figure` | 例如 `{"type":"figure","path":"figures/signal.png","caption":"图 1　采样响应","width_cm":12}`。图片路径相对输入 JSON，嵌入后保持纵横比。可通过 `max_height_cm` 指定高度上限，最终仍受版芯和栏宽限制 |
| 顶层 `styles` | 如 `{"title":"项目题名","body":"实验正文","heading1":"章标题","caption":"图题","equation":"公式","figure":"图段"}`。值为现有段落样式名称或 ID。单块也可用 `style` 指定；空白段上的直接格式可在未显式映射 body 时继承 |
| 顶层 `fonts` | 无模板时可指定 `body_cjk`、`heading_cjk`、`latin`、`math`。生成结果会列出实际写入的字体及可用性提示 |

现有文档可先用 `python scripts/word_styles.py 文稿.docx --json` 查看样式与直接格式，再按报告选中需要修改的 ID。例如为使用 `Normal` 的正文设置宋体配 Times New Roman：

```shell
python scripts/word_styles.py 文稿.docx --style-id Normal --cjk SimSun --latin "Times New Roman" --before-pt 0 --after-pt 6 --line-multiple 1.5 --output 字体调整稿.docx
```

### 清理 AI 装饰

新写段落或题注里的手打装饰点会自动清理。引用、语言学示例、代码等必须逐字保留的内容，可设块属性 `"preserve_text":true`。已明确是装饰的行内分隔符，可写为 `{"decoration":"•"}` 放入 `runs`；普通文本中的姓名、化学式和单位间隔号保持原样。

若标题在 Word 里反复变蓝，先查看目标样式和字符直接格式。主题强调色、继承颜色和显式 RGB 都可能影响显示。给目标样式写入黑色时，用下面第一条命令；保留其余样式和直接设色的字符。第二条命令只读比较母版与文稿的分节页眉页脚，并定位手打装饰点。查看报告后到原页确认，尤其留意模板自带的页码或图标。

```shell
python scripts/word_styles.py 文稿.docx --style-id Heading1 --color 000000 --output 黑色标题.docx
python scripts/check_decorations.py 文稿.docx --template 空白模板.docx --json
```

无模板且没有页码要求时，文稿默认使用空页眉、空页脚。若明确要求页码，在所需节内插入 Word 的 `PAGE` 域；支持首页、从指定页起算等要求时另行核对该节设置。图例的系列颜色、红色修订标记和超链接有各自用途，检查文字颜色时应分别处理。

### 没有母版时

| | 中文研究稿 `zh` | 英文研究稿 `en` |
| --- | --- | --- |
| 纸张与边距 | A4，四边 2.54 cm | US Letter，四边 1 in |
| 正文 | 12 pt，1.5 倍行距，首行 24 pt，段后 6 pt | 12 pt，双倍行距，左对齐，首行 0.5 in，段前后 0 pt |
| 中西文字体 | 中文正文优先 Noto Serif SC，标题优先 Noto Sans SC；西文优先 Times New Roman | 西文优先 Times New Roman；出现汉字时仍使用东亚字体槽 |
| 数学 | 两种预设优先 Cambria Math，然后检查本机其他适用数学字体 | 同左 |

本机字体库存决定实际选择。需要传统中文字体时，在无模板输入的顶层加入 `"fonts":{"body_cjk":"SimSun","heading_cjk":"SimHei","latin":"Times New Roman","math":"Cambria Math"}`。需要楷体时可指定 `KaiTi`；交付前检查接收方 Word 的同名字体。需要特定字库、字号或题注体例时，项目母版可完整表达这些选择。

中文学术论文的组成与编排可查 [GB/T 7713.2—2022《学术论文编写规则》](https://openstd.samr.gov.cn/bzgk/std/newGbInfo?hcno=0B963916637B8F34B295FCF4A51A1BE5)。上述字库与字号是本技能的编辑选择。英文预设借用常见 APA 正文的纸张、边距、行距与首行缩进；学校或期刊若要求完整 APA 或其他投稿格式，还需对应的标题页、页眉页码、参考文献等设置。可核对 [Purdue OWL 的 APA 格式说明](https://owl.purdue.edu/owl/research_and_citation/apa_style/apa_formatting_and_style_guide/general_format.html) 和 [APA 的段落对齐与缩进规范](https://apastyle.apa.org/style-grammar-guidelines/paper-format/paragraph-format)。
