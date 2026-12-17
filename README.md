<p align="center">
  <strong>简体中文</strong> · <a href="./README.en.md">English</a>
</p>

# lzl-pptx

> **做出有立体景深、有动效、有画作质感，而且发到微信就能直接打开的真 PPT。**

很多所谓的“动态演示技能”最后生成的其实是网页（HTML），发给同事或客户既不好改字，在微信里打开也不顺畅。**`lzl-pptx`** 坚持生成 **100% 原生可编辑的 `.pptx` 文件**：每一行标题、正文、数据条和印章都能在 PowerPoint 或常见办公软件里双击直接修改；同时利用平滑动效与多图层景深推镜，做出电影感、立体感与艺术画册级的展示效果。

---

## 为什么好用

- **真 PPT，双击就能改**：不压成整张死图片，不做成网页——交出去就是标准 `.pptx`，同事和客户打开直接能改字、改数字、挪位置。
- **有立体感与平滑动效**：支持四层画面按远近不同倍率推近（2.5D 景深感）、页面间流畅平滑过渡、背景画面无缝循环微动、数据进度条渐进生长等动态效果。
- **微信单个文件直发**：全部图片与动态视频直接嵌入文件内部，只用常见电脑预装中文字体（宋体 / 微软雅黑 / 楷体），典型作品仅 **1–8 MB**，微信发过去对方点开不丢图、不乱码、不跳错。
- **12 种真实画作质感，拒绝千篇一律**：从油画厚涂、宋元青绿山水、透明水彩到木刻版画、胶片暗房、手工毛毡微缩、建筑天光——每套都有专属的配色、留白与版面节奏，不再是满屏千篇一律的深蓝渐变模板。

---

## 12 种内置艺术风格总览

点击任意风格下的预览图或 `.pptx` 文件即可查看详情与下载真实可编辑样例：

![12 种物理画作质感 PPT 风格总览](./assets/previews/all-12-styles-catalog.jpg)

---

## 进阶动态示范：青绿山水 5 页动态活画 PPT

想看动态封面、四层立体景深推近和竖排题跋是怎么结合进一份 `.pptx` 的，可以先下载这份 **5 页完整示范文件（仅 7.21 MB）**：

- 👉 **直接下载可编辑示范 PPT**：[`examples/demos/ink-and-mineral-2.5d-demo.pptx`](./examples/demos/ink-and-mineral-2.5d-demo.pptx)

![青绿山水 5 页动态活画 PPT 样例](./assets/previews/ink-and-mineral-2.5d-demo.jpg)

---

## 12 套风格样例画廊（全部可直接下载打开体验）

每套样例均为 **4 页完整可编辑 `.pptx`**（单文件 `0.63–1.63 MB`），包含封面、图文阐述、动态数据进度条与优雅收尾四页完整节奏：

| # | 风格名称 | 适合场景 | 样例下载（`.pptx`） | 效果预览图 |
|---|---|---|---|---|
| 01 | **织光厚涂油画** (`woven-impasto`) | 品牌发布、高燃开篇、年度盛典 | [01_woven-impasto.pptx](./examples/styles/01_woven-impasto.pptx) | [查看预览图](./assets/previews/woven-impasto.jpg) |
| 02 | **古典罩染与印象外光** (`classical-and-impressionist`) | 文化策展、音乐艺术、人物专访 | [02_classical-and-impressionist.pptx](./examples/styles/02_classical-and-impressionist.pptx) | [查看预览图](./assets/previews/classical-and-impressionist.jpg) |
| 03 | **东方水墨与青绿岩彩** (`ink-and-mineral`) | 国风汇报、文化展示、战略发布 | [03_ink-and-mineral.pptx](./examples/styles/03_ink-and-mineral.pptx) | [查看预览图](./assets/previews/ink-and-mineral.jpg) |
| 04 | **透明水彩与钢笔淡彩** (`transparent-watercolor`) | 城市观察、读书旅行、生活分享 | [04_transparent-watercolor.pptx](./examples/styles/04_transparent-watercolor.pptx) | [查看预览图](./assets/previews/transparent-watercolor.jpg) |
| 05 | **木刻版画与专色套印** (`relief-printmaking`) | 创意设计、出版画册、专题叙事 | [05_relief-printmaking.pptx](./examples/styles/05_relief-printmaking.pptx) | [查看预览图](./assets/previews/relief-printmaking.jpg) |
| 06 | **手绘动画背景与绘本** (`editorial-and-anime-bg`) | 产品故事、教育科普、内容创作 | [06_editorial-and-anime-bg.pptx](./examples/styles/06_editorial-and-anime-bg.pptx) | [查看预览图](./assets/previews/editorial-and-anime-bg.jpg) |
| 07 | **炭笔素描与古典三色粉笔** (`charcoal-and-dry-media`) | 人物特写、工艺记录、深度报道 | [07_charcoal-and-dry-media.pptx](./examples/styles/07_charcoal-and-dry-media.pptx) | [查看预览图](./assets/previews/charcoal-and-dry-media.jpg) |
| 08 | **电影胶片与银盐暗房** (`analog-film-darkroom`) | 影像记录、夜色叙事、科技人文 | [08_analog-film-darkroom.pptx](./examples/styles/08_analog-film-darkroom.pptx) | [查看预览图](./assets/previews/analog-film-darkroom.jpg) |
| 09 | **羊毛毡微缩与立体纸雕** (`tactile-craft-diorama`) | 手作创意、亲子品牌、节日主题 | [09_tactile-craft-diorama.pptx](./examples/styles/09_tactile-craft-diorama.pptx) | [查看预览图](./assets/previews/tactile-craft-diorama.jpg) |
| 10 | **黑漆螺钿与铅条彩窗** (`sacred-ornamental-craft`) | 高端典藏、文博展陈、品牌礼序 | [10_sacred-ornamental-craft.pptx](./examples/styles/10_sacred-ornamental-craft.pptx) | [查看预览图](./assets/previews/sacred-ornamental-craft.jpg) |
| 11 | **建筑材料与自然光** (`architectural-material-light`) | 建筑空间、工业设计、极简商报 | [11_architectural-material-light.pptx](./examples/styles/11_architectural-material-light.pptx) | [查看预览图](./assets/previews/architectural-material-light.jpg) |
| 12 | **高定杂志静物摄影** (`editorial-luxury-still-life`) | 精品美妆、家居买手、质感生活 | [12_editorial-luxury-still-life.pptx](./examples/styles/12_editorial-luxury-still-life.pptx) | [查看预览图](./assets/previews/editorial-luxury-still-life.jpg) |

<details>
<summary>展开查看部分风格效果大图预览</summary>

#### 01. 织光厚涂油画（深色主题）
![织光厚涂油画](./assets/previews/woven-impasto.jpg)

#### 03. 东方水墨与青绿岩彩（浅色主题）
![东方水墨与青绿岩彩](./assets/previews/ink-and-mineral.jpg)

#### 04. 透明水彩与钢笔淡彩（浅色主题）
![透明水彩与钢笔淡彩](./assets/previews/transparent-watercolor.jpg)

#### 10. 黑漆螺钿与铅条彩窗（深色主题）
![黑漆螺钿与铅条彩窗](./assets/previews/sacred-ornamental-craft.jpg)

</details>

---

## 快速安装与使用

### 1. 安装到你的 AI 助手

直接把本仓库放进你电脑上的全局技能目录即可（兼容 Codex / Antigravity / Claude Code）：

```powershell
# 克隆到通用技能目录 ~/.agents/skills/lzl-pptx
git clone https://github.com/solplum/lzl-pptx.git "$HOME/.agents/skills/lzl-pptx"
```

> 装好之后重开一次对话，AI 助手就会自动识别 `lzl-pptx`。

### 2. 日常直接这样跟 AI 说

不需要记任何参数，直接把你的想法发给它：

- **直接按主题做动态 PPT**：“帮我用 `lzl-pptx` 做一份 6 页的季度复盘 PPT，要带平滑过渡动画，导出后可以直接发微信。”
- **指定某种画作质感风格**：“用建筑材料与自然光风格（或透明水彩风）帮我做一套产品介绍 PPT，画面高级、文字干净可编辑。”
- **做出立体景深 / 活画效果**：“帮我结合 `lzl-canvas` 审美做一个 2.5D 立体推镜的国风开场 PPT，要真正的 `.pptx` 文件，不要网页。”

### 3. 本地运行环境需求

如果你想在自己电脑上批量生成、自动导出截图并核验动画播放效果，只需准备好常见基础环境：

- Windows 系统，已安装 Microsoft PowerPoint（用于真实放映验证与导出预览图 / 视频）
- Python 3.10+（常用包：`python-pptx`、`lxml`、`pillow`、`numpy`、`pywin32`）
- 命令行可调用的音视频工具 `ffmpeg`

---

## 配套推荐

- **[lzl-canvas](https://github.com/solplum/lzl-canvas)**：提供本仓库全部 12 种物理画作媒介的美学规范与配图灵感，两者搭配使用效果最佳。

## 开源协议

[MIT License](./LICENSE)
