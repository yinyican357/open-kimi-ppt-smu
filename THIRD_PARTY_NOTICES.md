# 来源与授权范围

本课程项目由个人校版改进整理而来。原版设计参照 [Binaryify/open-kimi-ppt-skill](https://github.com/Binaryify/open-kimi-ppt-skill) 及 [WangEn 分支](https://github.com/WangEn/open-kimi-ppt-skill)。上游仓库已归档并说明因版权原因清空。参照分支的 [MIT 许可](https://github.com/WangEn/open-kimi-ppt-skill/blob/main/LICENSE) 所列作者为 Binaryify Zhuang，声明保留在 LICENSE 中。

本仓库保留逐页提纲和页面描述的工作方式，仅写出本项目使用的字段。SKILL.md 含原版英文入口全文。原文引用的独立设计库、Kimi 编辑器镜像、WASM 二进制和原版导出器不随本项目分发。此处的导出程序直接调用 python-pptx，不需要 Kimi 账号。项目与 Kimi、Moonshot AI 及上海海事大学没有官方合作或背书关系。

学校模板来自项目作者提供的上海海事大学汇报课件，保存在 assets/smu/agent/。三张底图及示例和预览中的校徽、校名、校训与相关设计不适用本项目的 MIT 许可，相关权利归各自权利人。本项目不授予商标权，也不代表学校。使用或再分发前请自行确认授权范围。仓库不含字体文件。

## 单独安装的依赖

- [python-pptx](https://github.com/scanny/python-pptx) 提供 OOXML 读写和默认空白演示文稿。
- [PyYAML](https://github.com/yaml/pyyaml) 读取及写入提纲。
- [Pillow](https://github.com/python-pillow/Pillow) 读取图片、估算文字和制作静态预览。
- [lxml](https://github.com/lxml/lxml) 处理 XML。
- [pywin32](https://github.com/mhammond/pywin32) 可选，用于 Windows PowerPoint 检查。

上述依赖与 PowerPoint 由各自的许可条款约束。

## 原文来源与修改范围

- [原版 SKILL.md](https://github.com/WangEn/open-kimi-ppt-skill/blob/07eeaadcb04c32c9adb107eb5c8608e6be4e1008/skills/open-kimi-ppt/SKILL.md) 及 [MIT 许可](https://github.com/WangEn/open-kimi-ppt-skill/blob/07eeaadcb04c32c9adb107eb5c8608e6be4e1008/LICENSE) 对应同一提交 `07eeaadcb04c32c9adb107eb5c8608e6be4e1008`。原文作者版权声明为 Copyright (c) 2026 Binaryify Zhuang。
- 原文 Git blob 为 `67ba362bc43680db55059d1a4519d9160053b6c9`。本项目更新了技能名和描述，原值保存在文件头注释中。新增的范围说明、校版工作步骤和四项实践以 SMU 注释标识。
- [LICENSE](LICENSE) 保留上游版权声明、许可条件与免责声明。第三方商标、学校标识、模板、字体和外部工具仍适用各自的权利或协议。
