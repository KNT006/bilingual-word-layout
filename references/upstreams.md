# GitHub 写作技能调研

2026-12-10 通过 GitHub API 核查仓库、Stars、许可证标识和默认分支提交，并读取对应入口。Stars 为本次查询的快照。下列链接固定到核查的版本。

| 项目与源码 | Stars | 仓库许可标识 | 本次选择 |
| --- | ---: | --- | --- |
| [Humanizer](https://github.com/blader/humanizer/blob/a32f24407364c74c812b43c15926d638bee1e072/SKILL.md) | 79,033 | MIT | 英文主编辑；本机已有官方克隆，已快进更新至 v4.0.0。检查含糊归因、重复限定和语气，逐项比对事实。 |
| [Humanizer-ZH](https://github.com/op7418/Humanizer-zh/blob/f4518a8eab97b8bfebc66a89d34320a89bef6930/SKILL.md) | 24,728 | MIT | 已安装。用于中文稿，重点检查施事者、否定、因果和确定程度是否被改写。 |
| [Stop Slop](https://github.com/hardikpandya/stop-slop/blob/8da1f030185bdfe8471220585162991eaeb970e9/SKILL.md) | 19,547 | MIT | 已安装。英文段落出现长铺垫、成组的模板句时按需复读，方法段仍按学科惯例用词。 |
| [Taste](https://github.com/Leonxlnx/taste-skill/blob/952435f63acece7d2fcb4b4d3c1786c1c43603e0/skills/taste-skill/SKILL.md) | 127,803 | MIT | 高星同名项目的入口为 design-taste-frontend，处理浏览器界面、字体和布局。论文 Word 交付采用项目母版。 |
| [AI Flavor Remover](https://github.com/hylarucoder/ai-flavor-remover/blob/919386756cf568edf0ac9bd40ae96a9eeea6e21e/README.md) | 1,222 | GitHub 未标识 | 中文提示词项目，只有 README。可参考按文体识别空泛表达的思路。另一个常见链接 B1lli/remove-ai-flavor-writing-skill 在核查时返回 404。 |
| [说人话 / Shuorenhua](https://github.com/MrGeDiao/shuorenhua/blob/dede75a3e4fbfa48e541b2e8b0b13e3d3ea30d0a/skills/shuorenhua/SKILL.md) | 3,023 | MIT | 已安装。适合中文实验说明、报告和工作文档；保留责任主体、条件、术语及数字，可仅标出问题。 |
| [女娲 / Nuwa](https://github.com/alchaincyf/nuwa-skill/blob/d9ae8e58dfbe42584b7d06684361ddd0061adafb/SKILL.md) | 40,137 | MIT | 用途是人物视角与风格建模。有作者授权的样稿时参考其表达习惯；普通论文沿用作者已有语域。 |
| [Writing Agent](https://github.com/dongbeixiaohuo/writing-agent/blob/e18b6743cef1ff7caecc72e00a376664ab9cc65d/claude-runtime/skills/style-modeler/SKILL.md) | 474 | MIT | 包括风格建模、素材提取与工作流编排，依赖其工作区。当前 Word skill 只需要对照原文修订。 |
| [HC3 检测工具](https://github.com/Hello-SimpleAI/chatgpt-comparison-detection/blob/1f8c15c28f87e09a5abfd86ee6e15005dc7d2119/README.md) | 1,523 | GitHub 未标识 | 中英文人类与 ChatGPT 问答语料和检测研究。未部署作者分类器。Word skill 用本地可解释的语句提示辅助改稿。 |
| [De-AI Prompt Enhancer](https://github.com/OUBIGFA/De-AI-Prompt-Enhancer-Writer-Booster-SKILL/blob/59eafed6c9ebee0cce142e2ea54aab41014afbe9/de-AI-writing/SKILL.md) | 1,041 | GitHub 未标识 | 核对其中文改稿和作者样稿入口。将文体、受众与逐字保留范围写入自己的任务说明；中文修订由已选技能承担。 |
| [Anti-defensive Writing](https://github.com/Adkid-Zephyr/anti-defensive-writing-Skill/blob/e65bd9d8bf8ed8b9af809e5aff8237d76370876d/skills/anti-defensive-writing/SKILL.md) | 7,997 | MIT | 额外核查。选用直接陈述证据的写法。该上游也倡导弱化不利结果；本技能保留预设指标、阴性结果和必要局限，采用独立编写的规则。 |

安装的四个写作技能由各自上游独立维护。本仓库存放 Word 工作流、原创编辑规则和本地检查脚本。文稿无需提交给第三方检测服务。
