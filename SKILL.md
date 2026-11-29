---
name: ppt-speaker-script
description: 按现有 PPT 和指定报告撰写中文逐页演讲稿、答辩稿或汇报口播，按 Page N、PPT 截图、正文交付可编辑 Word。需要同步制作学术 PPT 时可配合 academic-ppt-style。
---

# 开题答辩 PPT 与逐页讲稿

## 开题答辩 PPT

制作或修改整套 PPT 时，默认使用 `ppt-master`。有学术排版需求时可搭配另行安装的 [academic-ppt-style](https://github.com/Ciyusiji/academic-ppt-style) 并以用户自己的报告和样稿为准。页型与口播关系见[参考说明](references/proposal-defense-ppt.md)。按当次任务交付 PPT、讲稿或两者。

## 口播写作

1. 核对用户指定或确认的最新版 PPT，读取页序、图表和有用的演讲者备注。提供报告时，先从报告梳理为什么做、要解决什么问题、用什么证据验证，再按这条主线把口播分配到对应幻灯片。按 PPT 的页序和画面定位，报告、原始记录和试验方案用于核实事实，分别按已取得的结果、文献示例和拟开展的工作来讲。
2. 写成现场可以直接说出口的中文。标题、图表和数字用于引导听众看重点，正文用自己的话解释它们说明什么、为什么值得看，以及它们怎样引出下一步。用「请看左图」「红色这段」等定位语帮助听众跟上。
3. 关键问题页放慢，分段讲清研究动机、仍需解决的具体问题，以及后续怎样通过试验、数据对照或模型逐项验证。给每层意思留出停顿，需要时在正文用「〔停一拍〕」提示。问题页先交代验证思路，具体操作在方案页展开，并回扣原先提出的问题。时长以用户要求为准，未给时长时给关键问题和验证多留篇幅。
4. 用上页留下的问题或得到的观察，引出下页的证据、方法或判断。目录页用一句话承上启下。写完连读相邻页的正文，检查研究动机与验证安排能否接上，翻页时听众能否跟上。

## Word 格式与核对

1. 默认交付可编辑 DOCX，正文从 `Page 1` 或指定的第一张幻灯片开始。每组顺序固定为 `Page N`、该页完整截图、该页口播正文。页码用英文 Page 加空格和阿拉伯数字。用户只指定部分页时，沿用原 PPT 页码。截图等比居中。沿用 A4、黑字、宋体中文、Times New Roman 西文、1.5 倍行距、正文首行缩进两字，按页面内容调整图宽。同组三部分留在同一 Word 页，自然分页。用户另给模板或格式时按当次要求。
2. 渲染后对照同一版 PPT，逐组检查 Page 标签、截图和正文是否对应且完整同页，核对页数、页序、重点数字、单位和表述。交付讲稿时写明使用的 PPT 版本，方便核对。

## 可选脚本

- Windows 上有 PowerPoint 时，用 [export_pptx.ps1](scripts/export_pptx.ps1) 导出 `01.png`、`02.png` 等真实截图。也可以使用其他可靠渲染器或用户提供的完整截图。示例

  ```powershell
  .\scripts\export_pptx.ps1 -Pptx 'presentation.pptx' -OutputDir 'slides'
  ```

- 用 [build_docx.py](scripts/build_docx.py) 将 UTF-8 JSON 和截图合成 Word。运行环境需要 `python-docx`。可参照 [JSON 输入示例](examples/speech.example.json)。JSON 按页序列出 `page`、`image` 和 `text`，`width_cm` 可选。图片路径可相对 JSON 文件。正文可用空行分段。

  ```json
  [
    {
      "page": 1,
      "image": "slides/01.png",
      "text": "各位老师好。今天汇报本课题的研究背景、试验方案与阶段成果。",
      "width_cm": 9.2
    }
  ]
  ```

  ```powershell
  python .\scripts\build_docx.py speech.json '逐页讲稿.docx' --title '逐页讲稿'
  ```

