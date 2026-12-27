# 版本变更

## 原文增量版

- `SKILL.md` 从上游英文入口直接修改。更新 name 和 description，保留原始字段注释、英文正文、20 个标题及原有顺序。原版 202 行，校版 272 行。
- Step 0 和 Step 1 增加 Python 环境、学校素材、版式与提纲检查。
- Step 2 和 Step 3 加载学校模板、配置文字层级、按全稿页码定位跑步动图。
- Step 4 和 Step 5 校验版式及导出文件。通过 页面.csv、检查.csv 和可选的 PowerPoint 渲染查看结果。
- `tests/test_entry.py` 检查原文完整性、四项改进的位置和本地链接。删除旧版本的入口合并工具及相应测试。
- 保留课程版的脚本、样式、七种正文布局、个人模板说明、五页样稿与独立 Python 导出。公开包与本机安装使用同一入口。

## 课程版功能

| 功能 | 实现文件 |
|---|---|
| 学校底图和通用底图 | assets/smu/、scripts/smu_layouts.py |
| 字体、字号、颜色和字重 | reference/smu.yaml、scripts/smu_layouts.py |
| 跑步 GIF、进度条和页码重算 | assets/smu/runner.gif、scripts/update_progress.py |
| 生成前检查、PPTX 回读和实机检查 | scripts/smu_check.py、scripts/smu.py |
