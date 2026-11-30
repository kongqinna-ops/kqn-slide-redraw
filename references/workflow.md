# 本地转绘脚本

使用 `python <技能目录>/scripts/redraw.py <命令> ...`。提取和构建需要 Pillow、python-pptx，PDF 提取另需 PyMuPDF。清理需要 OpenCV 和 NumPy。优先使用现有 Python 环境。基础流程无需外部模型。

## 提取页面

`extract <源PPTX或PDF或图片> [后续图片 ...] --work <新目录>` 生成 PNG 和 layout.json。PPTX 自动提取由单张近满版、无裁切、无旋转图片构成的页，记录其原始坐标。其他页标为 preserve，构建时保留原页。PDF 以 144 DPI 渲染。PDF 和图片创建与首张同画幅的页面，其余页等比居中。

## 修补文字底图

`clean <源图PNG> <掩膜JSON> <修补后PNG>`

```json
{"vertical": [[45, 32, 610, 89]], "horizontal": [], "inpaint": [[754, 530, 779, 561]], "ellipses": [[760, 601, 775, 621]]}
```

像素坐标为 [左, 上, 右, 下]，右下边界排除。从上下或左右边界插值时，选择背景沿对应轴连续、文字旁无结构干扰的区域。相邻行可用一个共同掩膜覆盖字迹和阴影。数字圆环内用小椭圆避开边缘。还可用 mask_image 指定同尺寸的灰度掩膜图，白色区域需填补。相对路径以掩膜 JSON 为基准。检查清理后 PNG，再叠文字。

## 构建 PPTX

编辑 layout.json，给目标页填入 clean（修补底图路径）及 texts（文本对象列表）。clean 与原图像素尺寸一致。相对路径以 layout.json 为基准。保留生成的源信息和页序。未填写 clean 的页面沿用源页或原图。

```json
{
  "box": [55, 35, 720, 52],
  "size_pt": 29,
  "font": "Microsoft YaHei",
  "align": "left",
  "rotation": 0,
  "tracking_pt": -0.15,
  "paragraphs": [
    [{"text": "标题", "color": "F6F9FA", "bold": true}]
  ]
}
```

box 为原图像素 [左, 上, 宽, 高]。用字号和字距微调实测宽度，为软件字体差异预留余量。文字框默认垂直居中，可设 anchor 为 top。默认关闭自动缩放及换行，可用 wrap 启用换行。run 可覆写 font、size_pt，并设置 bold、italic。默认微软雅黑写入西文及东亚字体属性。转 270 度的标签以文字框中心为旋转中心。

`build <layout.json> <新PPTX>`

将成品通过目标演示软件导出 PDF，可再用 extract 拆成 PNG 与源页对比。LibreOffice 可用 `soffice --headless --convert-to pdf --outdir <目录> <PPTX>`。若图表保留在底图，改百分比文字不会带动柱高变化。
