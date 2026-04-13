# PPT Animation State Exporter

一个 Windows 小工具，用放映模式逐步推进 PPT 动画，把每次动画结束后的完整画面导出为 PNG，并自动合成为 PDF。

这个工具适合下面几类场景：

- 需要把带动画的汇报稿转成“可阅读版 PDF”
- 需要保留每次点击后的最终画面，而不是只导出原始静态页
- 需要兼容本机演示软件的真实渲染结果

## 功能

- PowerShell 负责驱动 PPT/WPS 放映、逐步推进动画、截图
- Python 负责把截图合并为 PDF
- 按放映顺序逐页处理 PPT
- 无动画页导出 1 张完整截图
- 有动画页按每次点击后的结束状态各导出 1 张截图
- 自动生成顺序清单 `manifest.csv`
- 自动把全部截图合成为一个 PDF
- 已处理 Windows DPI 缩放，避免只截到左上角

## 运行环境

- Windows
- PowerShell 5.1+ 或 PowerShell 7+
- Python 3.9+
- Pillow
- 本机安装以下任一演示软件，并支持 `PowerPoint.Application` COM 自动化
  - Microsoft PowerPoint
  - WPS 演示

## 项目结构

```text
ppt-animation-state-exporter/
  export_ppt_animation_states.ps1   # 主入口，控制放映、截图、生成清单
  images_to_pdf.py                  # Python 辅助脚本，把 PNG 合并成 PDF
  requirements.txt                  # Python 依赖
  README.md
  TESTED_ENVIRONMENT.md
```

## 本机验证环境

这个项目是在以下环境上整理和验证的：

- Microsoft Office 家庭和学生版 2021 - zh-cn `16.0.19822.20142`
- WPS Office 2023 专业版 `12.1.0.25222`
- Python `3.13.5`
- Pillow `11.1.0`

说明：

- 这类工具依赖“本机放映渲染结果”，所以最终画面由你电脑上的 PowerPoint 或 WPS 演示决定。
- 仓库只记录依赖软件名称和版本，不包含任何商业软件安装包。

## 安装依赖

```powershell
pip install Pillow
```

如果你电脑上还没有演示软件，需要先安装以下任一项：

- Microsoft PowerPoint
- WPS 演示

它们必须能在本机通过 `PowerPoint.Application` COM 被调用，否则脚本无法控制放映。

## 安装与检查

建议按这个顺序检查环境：

1. 安装 PowerPoint 或 WPS 演示
2. 安装 Python 3
3. 安装 Python 依赖

```powershell
pip install -r requirements.txt
```

4. 确认命令可用

```powershell
python --version
```

5. 在 PowerShell 中运行脚本

## 用法

最简单的调用：

```powershell
powershell -ExecutionPolicy Bypass -File .\export_ppt_animation_states.ps1 `
  -PresentationPath "G:\Workspace\终稿_可阅读版本.pptx"
```

指定输出目录：

```powershell
powershell -ExecutionPolicy Bypass -File .\export_ppt_animation_states.ps1 `
  -PresentationPath "G:\Workspace\demo.pptx" `
  -OutputDirectory "G:\Workspace\demo_export"
```

生成 PDF 后删除中间截图，只保留 `manifest.csv` 和 PDF：

```powershell
powershell -ExecutionPolicy Bypass -File .\export_ppt_animation_states.ps1 `
  -PresentationPath "G:\Workspace\demo.pptx" `
  -DeleteImagesAfterPdf
```

## 输出结构

默认会创建一个时间戳目录，例如：

```text
demo_animation_steps_20260413_110914/
  images/
    001_slide01_static.png
    002_slide02_click01.png
    003_slide02_click02.png
  manifest.csv
  demo_animation_steps.pdf
```

`manifest.csv` 会记录每个输出页和原始幻灯片、点击序号的对应关系。

## 参数

- `PresentationPath`: 必填，目标 `.ppt` 或 `.pptx`
- `OutputDirectory`: 可选，输出目录
- `StartupDelayMs`: 放映启动后的等待时间，默认 `2000`
- `SlideDelayMs`: 切换到某页后的等待时间，默认 `700`
- `ClickDelayMs`: 触发某一步动画后的等待时间，默认 `1800`
- `DeleteImagesAfterPdf`: 可选，生成 PDF 后删除 `images/`

## 已知限制

- 工具通过“真实放映 + 屏幕截图”工作，所以运行期间不要抢占全屏窗口。
- 如果动画里有视频、计时器或很长的自动播放效果，可能需要调大 `ClickDelayMs`。
- 多显示器环境下，脚本会抓取当前放映所在显示器的完整像素区域。
- 某些复杂动画可能在不同软件里渲染略有差异，这是 PowerPoint / WPS 本身的差异，不是脚本逻辑问题。

## 推送到 GitHub

创建空仓库后，正常推送流程就是：

```powershell
git remote add origin https://github.com/<your-account>/ppt-animation-state-exporter.git
git push -u origin main
```

如果已经存在 `origin`，先改地址：

```powershell
git remote set-url origin https://github.com/<your-account>/ppt-animation-state-exporter.git
git push -u origin main
```

## License

MIT
