---
name: lzl-pptx
description: >-
  Native dynamic & 2.5D/3D-feeling PowerPoint (.pptx) generator combining lzl-canvas
  optional fine-art direction, native data charts, tables and branching diagrams, Google Flow (Nano Banana 3 images, Image Extract
  2.5D layers, Omni 1.2 Flash cinemagraphs) via lzl-google-flow, OOXML Morph &
  staggered timing animations, WeChat single-file delivery, and Microsoft PowerPoint
  COM visual verification. Use when the user asks to make a dynamic or 3D-style
  editable .pptx (NOT HTML slides), combine lzl-canvas / Google Flow into PPT, or
  ensure cross-platform PowerPoint + WPS + WeChat compatibility.
---

# LZL PPTX · 原生动态演示

先决定观众需要理解什么，再安排证据、构图和放映顺序。交付可编辑的 PowerPoint 单文件。手工坐标和定制脚本与标准生成器执行同一套审美验收。

## 1. 先读材料，确定每页职责

- 提取受众、观看距离或手机阅读、现场讲述或无人播放、页数与时长、品牌、必须保留的文字数据和素材、风格偏好、媒体预算。以用户指令为准，从已有材料能确定的直接采用。
- 改稿先看原稿全部缩略图，细读最密、最重要的页面。记录原有结论、单位、分母、时间、限定条件、来源和图表关系。数据冲突保留原意并标疑，不自行补齐、改写医学结论或更换真实证据。
- 先在工作上下文内写逐页提纲。每页用一句话概括观众应记住什么，列出直接支撑它的图或事实、阅读次序和转向下一页的理由。优先把结论放到标题，删去无信息量的副题、重复数字、假页签和装饰英文。未授权改文案时保留原字句，通过层级表达重点。
- 投影、阅读和自动播片分别设计。高密度资料需保留时，先梳理主证据与补充证据，按获准范围使用分步讲解、附录或拆页。固定页数时优先收回装饰面积、压缩重复结构。不可静默丢内容、缩小到无法阅读或改变范围。

## 2. 用真实内容定版

阅读 [版式与视觉验收](references/layout-grammar.md)。从内容关系选择版式，允许为并列比较保留相同基准。首先设计最难的证据页，再选一个视觉主导页验证同一套字体、色彩与图像语言。长稿先用实际渲染检验代表页，合格再扩展。无需为常规选择反复请示。

- **专业讲解、医疗、数据与业务**。沿用适合的品牌体系，优先真实图像、直接标注、原生图表和流程，必要时用纯色背景。每张图都要说明它帮助理解哪件事。不要默认给所有页面铺画。
- **艺术展示或明确点名画风**。阅读 lzl-canvas 的载体说明与一个匹配画材包。把画材用于主题本身或有意义的环境。医学油画可用于有依据的器械特写或非诊断性概念图。临床原图、解剖事实和统计数据保持可追溯。文化题材可用题跋、印章，其他题材按内容判断。
- **重新设计**。先移除底图、边框、阴影和色彩，检查剩下的黑白缩略图能否一眼看出主次。重新组织阅读路径与证据，不沿用旧脚本的位置循环换皮。仅要求换色、统一品牌或有固定母版时保留原布局。
- 内置 12 套样例用于参考材料、光线和色板。四页顺序、三个指标、三卡片收尾均为旧样例的特定内容，不作为默认结构。参考 [可直接编译的非艺术示例](examples/brief-demo.json) 了解数据、决策和验收如何衔接。

## 3. 让素材与动态服务讲解

先读 [动效与放映顺序](references/motion-choreography.md)。先保证静态页能独立读懂，再决定要不要动。允许只在关键页使用动画。演讲者控制用点击分组，无人播放用自动时序。判断条件先于结果，连线随目标节点出现。图例、坐标轴、比较基准和必要语境保持可见。

仅在需要生成素材时阅读 [Flow 与画材管线](references/flow-and-canvas-pipeline.md) 和 lzl-google-flow。遵守当前账号、预算、模型及工具规则。视频或收费操作先核价并按授权执行，不默认提交。分层景深使用配准透明图和匹配的 !! 锚点，封面视频可选，禁止外部媒体链接和 .glb。

## 4. 编译并保留原生结构

读 [规格与用法](references/deck-spec-schema.md)。新稿优先用内容区域，保留自由坐标用于精细构图。数据用原生 chart、table 或带完整数据标注的可编辑图元，分支用 process。图像与视频独立嵌入，标题、正文、注解、节点均须可编辑，禁止整页图片化。显式中西文字体和 noAutofit，默认选 Windows 预装字体。确认实际字体替换与行距。

以下从安装目录运行，工作区项目使用其 uv 环境并传脚本绝对路径。构建前核对依赖 python-pptx、lxml、Pillow、numpy、pywin32、ffmpeg、ffprobe 和桌面 PowerPoint。输出写入任务专属目录，避免覆盖原文件。

```powershell
uv run python scripts/build_from_spec.py <spec.json> <output.pptx>
uv run python scripts/verify_pptx.py <output.pptx> --verify-dir <new_verify_dir> --video <preview.mp4>
```

改稿时可加 `--baseline <previous.pptx>`，需页序对应。旧式定制脚本也必须运行上述验证器。单文件争取小于 15 MB，超过 20 MB 禁止交付。媒体用 H.264 yuv420p、首帧海报与嵌入资源。禁止不透明全幅图遮视频。transition 在 timing 和 extLst 前，cTn ID 唯一，动画目标必须存在。

## 5. 先自动检查，再独立看图

1. 完成 OPC、真实 PowerPoint COM、PNG 和 CreateVideo。阅读 visual_review.json，处理每个 error，逐项复核 review。静态预检、文件存在和帧差只能证明部分条件。COM 不可用时如实记录缺口，不宣称动态验收完成。
2. 用当前宿主能真实显示本地图片的工具逐页看 slide_*.png，检查全稿缩略图、原尺寸正文及全部 playback_*.jpg。对流程图、擦除、视频首尾和可疑帧按时间戳提取更密集的原尺寸帧。点击稿另验真实点击顺序。检查方法与退回标准见版式说明。不能用模型自评分、脚本退出码或目录列表替代看图。
3. 在独立复核轮次只看原需求、原资料与成片，不先看设计解释。能安排独立评审时优先让评审者指出第一眼所见、核心结论、证据位置和读不清的内容。记录具体页码、证据和处理结果。任一关键页主次不明、数据不实、文字遮挡或动画错序，回到对应步骤重做并用新目录复验。
4. 交付说明体积、可编辑范围、PowerPoint 实测、人工未确认项和剩余限制。未实测 WPS、手机微信或放映点击操作时明确列为待验证。未经授权不外发、不发布。
