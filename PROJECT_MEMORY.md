# 项目接续记录

在新电脑上继续维护时，先打开这份记录，再用 `git status -sb` 和 `git log -3 --oneline --decorate` 核对眼前的工作副本。后续任务、取舍和验收结果都可以写回此文件。

## 当前交接点

| 项目 | 记录 |
| --- | --- |
| 维护目标 | 让中英文稿件按用户的 Word 母版生成，并帮助作者定位排版和行文问题。核心功能可在本机独立运行。 |
| 开发主线 | [KNT006/bilingual-word-layout 的 main 分支](https://github.com/KNT006/bilingual-word-layout/tree/main)，MIT 许可证。跨电脑交接取主线的最新记录。 |
| 已发布版本 | [v0.1.0](https://github.com/KNT006/bilingual-word-layout/releases/tag/v0.1.0)，代码提交 `1f7f753`。发行页提供技能 ZIP、Python wheel、示例 Word 文件及 SHA-256 校验值。 |
| 已完成验证 | 发行提交通过 Linux、Windows、Intel macOS 的测试。Linux 安装了 LibreOffice Writer 与中文字体。可逐项查看[发行提交的 CI 记录](https://github.com/KNT006/bilingual-word-layout/actions/runs/48582325999)。 |
| 待验证场景 | Apple Silicon 原生运行；用户实际院校或期刊母版在目标字体和目标 Word 版本下的逐页效果。取得对应设备或样稿时再记录结果。 |

## 继续开发时保留的决定

| 遇到的情况 | 已确定的做法 |
| --- | --- |
| 项目有空白母版 | 优先使用指定的 DOCX/DOTX，沿用分节、页码域、段落样式、中西文字体及颜色。多份候选时明确选用哪一份。无母版、无更具体要求时才使用中文或英文学术预设。 |
| 中英混排与公式 | 中文和西文字体分别映射。LaTeX 输入转换为可编辑的 Word 原生公式（OMML）。换电脑后核对母版用字是否装齐，用目标软件检查分式、上下标与行高。 |
| 颜色、页眉页脚与圆点 | 学术预设采用黑字、空页眉页脚。保留母版要求的页码及有意义的颜色。清理手打装饰点，保留姓名间隔号、单位乘点、数学符号与真正的列表。 |
| 图表前出现大块空白 | 先定位问题页与相邻段、图、表或分节，再查段前分页、与下段同页、图尺寸等设置。在副本上修改，用同一渲染器比较受影响页面。 |
| 用户要求去 AI 味或防御性语言 | 减去套话和空泛自辩，保留主体、条件、数字、引文、否定和研究局限。仅做排版时保留原文。内置检查给出供复读的句子。 |

主要设计参考和写作工具的采用理由见[中文 README](README.md)与[上游调研](references/upstreams.md)。Humanizer、Humanizer-ZH、Stop-Slop、Shuorenhua 是原环境另装的四个可选技能；新机按需从调研中的对应上游恢复。

## 换电脑后的第一次运行

1. 安装 Git 和 Python 3.10 或更高版本。在线取回源码：

   ```shell
   git clone https://github.com/KNT006/bilingual-word-layout.git
   cd bilingual-word-layout
   git log -1 --oneline --decorate
   ```

2. 建立独立环境。Windows PowerShell 运行：

   ```powershell
   py -m venv .venv
   .\.venv\Scripts\Activate.ps1
   ```

   macOS 或 Linux 运行：

   ```sh
   python3 -m venv .venv
   . .venv/bin/activate
   ```

3. 在已激活的环境中，从仓库根目录运行：

   ```shell
   python -m pip install -e ".[pandoc,render]"
   word-layout doctor
   python -m unittest discover -s tests -v
   python tests/smoke_installed.py
   ```

   最后一条命令会在临时目录调用安装后的 CLI，生成中英文 DOCX，并检查行内、独立公式的原生节点。需要逐页渲染时，在系统安装 LibreOffice Writer 和稿件所用字体，或在 Windows 使用桌面 Word。安装为 Codex 技能的目录和调用示例见 [README](README.md#在-codex-里使用)。

4. 在新 AI 会话中打开这个仓库目录，粘贴下面这段，并补上本次任务：

   > 请先读 AGENTS.md 和 PROJECT_MEMORY.md，检查当前分支与未提交修改。我的本次任务是「……」。沿用已确认的排版偏好，完成后运行相关验证，把已完成、尚待验证和下一步写回项目记录。

## 到哪里改

| 任务 | 入口 |
| --- | --- |
| 调整技能工作流、写作偏好或上游选择 | [SKILL.md](SKILL.md)、[中英文改稿](references/editorial.md)、[上游调研](references/upstreams.md) |
| 修改模板填充、段落样式、字体与公式 | [生成器](scripts/build_docx.py)、[样式工具](scripts/word_styles.py)、[输入与模板约定](references/authoring.md) |
| 修改 Markdown 支持范围 | [Markdown 转换](scripts/markdown_input.py)、[示例稿](examples/quickstart.md)。当前支持简单表格、单层列表、本地图片与公式；脚注、复杂表格等边界见[输入说明](references/authoring.md)。 |
| 修改分页、装饰或行文提示 | [分页诊断](scripts/audit_layout.py)、[页眉与装饰检查](scripts/check_decorations.py)、[行文检查](scripts/check_prose.py)、[分页验收](references/pagination.md) |
| 验证并提交改动 | [测试目录](tests/)、[开发说明](CONTRIBUTING.md)、[跨平台 CI](.github/workflows/test.yml) |

## 交接日志

| 日期 | 变更与依据 | 下次从哪里接 |
| --- | --- | --- |
| 2026-12-10 | 发布 MIT 版 v0.1.0；发布文件和 CI 记录见上方链接。 | 重现该版时检出标签 `v0.1.0`。 |
| 2026-12-11 | 添加换机记录和 AI 接手入口。在新建的 Windows / Python 3.11 环境执行上文命令：`doctor` 确认核心依赖就绪，19 项单测中 18 项通过、1 项因未安装 LibreOffice 跳过；安装后的 CLI 生成示例并通过公式检查。 | 日常开发取 `main`；有真实母版问题时先在本地复现，公开测试使用可分享的最小样本。 |

下次交接在表尾追加一行，写清日期、改动、已运行的命令和结果，以及未完成项的接续位置。涉及账号凭据、私有母版或未公开稿件时，只记录恢复所需的工具或操作。要让下一台电脑取到新进展，请把可共享的改动和日志一起提交并推送到交接分支。
