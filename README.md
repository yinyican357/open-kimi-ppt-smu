# open-kimi-ppt-smu

把逐页提纲生成为可编辑的 PowerPoint 课件，用于课程汇报、组会和答辩。可以在 Agent 中调用，也可以单独运行 Python 脚本。

[校版 SKILL.md](SKILL.md) 在 [原版英文入口](https://github.com/WangEn/open-kimi-ppt-skill/blob/07eeaadcb04c32c9adb107eb5c8608e6be4e1008/skills/open-kimi-ppt/SKILL.md) 上直接插入四项改进。英文正文保留原版定义与 Step 0–5，中文段落给出校版的具体操作。下载后即可查看，无需合并。

[查看提纲](examples/example.yaml) · [下载五页样稿](examples/example.pptx) · [阅读技能入口](SKILL.md) · [查看变更](CHANGELOG.md)

![PowerPoint 实际渲染的五页样稿](examples/preview.png)

学校标识和背景图不在代码的 MIT 许可范围内。替换背景请参阅[个人模板导入说明](assets/smu/agent/README.md)。

## 四项 DIY 改进

| 功能 | 做法 | 主要文件 |
|---|---|---|
| 固定模板 | 封面、正文和结束页分别加载背景。默认使用上海海事大学模板，保留校徽和校训，可切换通用模板，支持[导入自己的模板](assets/smu/agent/README.md)。 | [smu_layouts.py](scripts/smu_layouts.py) |
| 统一文字 | 中文用微软雅黑，英文和数字用 Times New Roman。页标题 24 磅，小标题及表头 18 磅，正文、公式及表格内容 16 磅，图注 16 磅，页码 12 磅。 | [smu.yaml](reference/smu.yaml) |
| 动画进度条 | 用“页宽 × 当前页码 ÷ 总页数”计算蓝条长度。封面参与计数，默认隐藏进度条。跑步 GIF 在当前页循环，翻页时重新定位。 | [update_progress.py](scripts/update_progress.py) |
| 自动检查 | 先估算文本容量、边界和遮挡，再读取实际 PPTX 核对文字、表格、背景、进度条和图片。 | [smu_check.py](scripts/smu_check.py) |

## 对照原版 SKILL.md

在 [主入口](SKILL.md) 的源代码视图搜索 `SMU DIY` 可以定位四项新增规则。

| 原版步骤 | 校版增加的操作 |
|---|---|
| Step 0 检查环境 | 检查字体、背景图片、动画资源和 Python 依赖 |
| Step 1 阅读材料 | 读取主题配置，确认受保护页和逐页提纲 |
| Step 2 明确需求 | DIY 1 确定模板，用户指定内容优先 |
| Step 3 生成文稿 | 按页型装载底图，应用 DIY 2 文字规则及 DIY 3 进度条 |
| Step 4 校验 | DIY 4 检查位置、最低字号、页码和预览 |
| Step 5 交付 | 回读 PPTX，核对两份 CSV 并交付项目 |

校版从逐页 YAML 生成课件，按下方命令运行。英文原文中的 Node.js、WASM、浏览器导出、字体嵌入及原版外部路径只适用于上游环境。仓库不包含上游的编辑器、设计资料库及二进制导出组件。

## 在 Windows 上运行

使用 Python 3.10 或更高版本。预览和排版检查需要本机已安装微软雅黑和 Times New Roman 及其粗体。字体未嵌入 PPTX。请只处理可信来源的提纲、配置和媒体。

下载并解压仓库，在包含 SKILL.md 的目录打开 PowerShell，执行以下命令。

~~~powershell
python -m venv .venv
$py = ".\.venv\Scripts\python.exe"
& $py -m pip install -r requirements.txt
& $py scripts/smu.py build examples/example.yaml build/demo
& $py scripts/smu.py check examples/example.yaml build/demo
~~~

打开 `build/demo/deck.pptx` 放映。示例有 5 页，检查 63 个文本框及表格单元格。重复 build 时改用新目录。输出还包含页面描述文件、媒体、静态预览、页面.csv 和检查.csv。

### 课堂演示

1. 把生成的课件另存为 `build/changed.pptx`，将第 2 页第一行正文字号改成 20 磅并保存。
2. 在同一窗口执行 `& $py scripts/smu.py check examples/example.yaml build/demo --deck build/changed.pptx`。检查应发现与原提纲不一致。PowerPoint 重存也可能改变其他对象。
3. 用未修改的课件再次执行上面的 check，比较结果。

如需额外检查实际放映画面，请安装桌面 PowerPoint，然后运行下列命令。

~~~powershell
& $py -m pip install pywin32
& $py scripts/smu.py check examples/example.yaml build/demo --office
~~~

## 在 Agent 中使用

把包含 SKILL.md 的整个目录安装到技能搜索目录下，文件夹名为 `open-kimi-ppt-smu`。检查文件路径应为 open-kimi-ppt-smu/SKILL.md，避免重复嵌套同名文件夹。如果已有同名校版，建议保留原安装，直接在独立工作目录运行本项目。确保 Agent 使用安装了依赖的解释器。

> 使用 $open-kimi-ppt-smu，按 examples/example.yaml 生成 5 页汇报，保留提纲顺序，导出后核对字号和页码。

[版式手册](reference/smu.md) 包含公式、表格、知识点、分块、单图分析、多图和成果展示七种布局。通过 layout 明确指定，省略时采用知识点布局。手动改页后，使用 `& $py scripts/update_progress.py 原稿.pptx 更新稿.pptx` 另存更新页脚的副本。

## 核对原文与四项改进

运行 `& $py -m unittest discover -s tests -p test_entry.py -v`。[入口测试](tests/test_entry.py) 仅在内存中去除 SMU 新增段落，并用 YAML 注释中的原始字段还原文件头。测试将结果与原版的 SHA-256 比较，再检查四项规则各自所在的步骤。校验按 UTF-8 和 LF 换行进行，可在离线环境执行。

已安装原版时，在仓库根目录执行 `git diff --no-index -- "$HOME/.codex/skills/open-kimi-ppt/SKILL.md" SKILL.md` 可查看差异。Git 发现差异时退出码为 1。

## 验证与范围

运行 `& $py -m unittest discover -s tests -v`。测试使用临时文件，不修改示例。自动检查无法替代人工审阅内容及实际播放动画。

本项目是对 [open-kimi-ppt 参考分支](https://github.com/WangEn/open-kimi-ppt-skill) 的课程实践。公开版只实现本项目提纲涉及的页面元素，通过 [独立导出程序](scripts/export_pptx.py) 写入 PPTX。无需 Kimi 账号、原版 Skill、浏览器编辑器或 WASM。未提供原版的任意 PPTX 导入、整页复刻和在线编辑功能。

参见 [LICENSE](LICENSE) 和 [第三方来源说明](THIRD_PARTY_NOTICES.md)。本项目为个人课程作品，未获学校或 Kimi 官方背书。
