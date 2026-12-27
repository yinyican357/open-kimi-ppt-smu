# 导入个人模板

默认配置为 `profile: agent`，使用本目录的上海海事大学模板，校徽与校训随背景保留。通用模板对应 `profile: default`。切换模板只更换背景，不会自动识别母版或移动文字。

## 准备三张底图

在 PowerPoint 中保留有权使用的标识和装饰，移除示例文字、页码和进度条。将封面、正文和结束页分别导出为 16∶9 PNG，建议 1920 × 1080。按顺序命名为 cover.png、content.png 和 final.png。正文底部为进度条留白。

## 在仓库根目录操作

按照主 README 安装依赖后，在同一 PowerShell 窗口首次执行以下命令。

~~~powershell
New-Item -ItemType Directory -Force assets/smu/personal
Copy-Item reference/smu.yaml local.yaml
~~~

把三张 PNG 放入 assets/smu/personal/。打开 local.yaml，将第一处 `profile: agent` 改为 `profile: personal`，以 UTF-8 保存。生成并检查时均指定该文件。

~~~powershell
& $py scripts/smu.py build examples/example.yaml build/personal --style local.yaml
& $py scripts/smu.py check examples/example.yaml build/personal --style local.yaml
~~~

打开 build/personal/deck.pptx，核对第 1 页封面、第 2 至 4 页正文和第 5 页结束页。若文字盖住标识，请调整底图的留白。再次生成请换用新输出目录。省略 --style local.yaml 即可恢复校版。

Git 默认忽略 local.yaml、个人图片目录及 build/。通过网页上传文件时，请手动排除这些本地文件。
