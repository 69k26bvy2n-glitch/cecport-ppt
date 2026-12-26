# cecport-ppt · 中电港风格 PPT 技能包

把任意 PPT / Word / PDF / 图片材料重排为中电港 CECport 品牌风格的原生可编辑 PPTX：
咨询报告信息图风，按内容关系选版式骨架，覆盖架构 / 流程 / 数据图型与大字图片页。
V2.1 新增**强度三档配额 + 招式卡库（61 招）+ 装饰负面清单**：不用整页模版，也避免产出全是「白卡配段落」。
V2.2 把**第三批六页型收编进 `cec_pages.py`**（数据看板 / 环形占比 / 蜂窝生态 / 分组轨 / 雷达画像 / 日历排期），
数据全参数化、几何按可用区现算、条数变化自动重排——固定的是组织结构，不是整页模版。

## 安装

把整个 `cecport-ppt/` 目录放进宿主环境的技能目录即可（目录名保持 `cecport-ppt`，
入口是本目录的 `SKILL.md`）。常见位置：

- 豆包 / 通用 Agent：`<agent_mode>/workspace/.user_skills/cecport-ppt/`
- Claude Code 等：`~/.claude/skills/cecport-ppt/`
- 自建 Agent：任意技能根目录，只要 `SKILL.md` 在该目录下

## 依赖

- Python 3.9+：`pip install -r requirements.txt`
  （`python-pptx` / `svgpathtools` / `Pillow`；仅 `outline_numeral()` 等距空心巨字
  另需 `numpy` + `opencv-python-headless`）
- 字体：MiSans（常规 + 粗体）。完整包自带 `assets/fonts/`，跑 `bash scripts/install-fonts.sh`
  装到 `~/Library/Fonts`（Windows 用 `install-fonts.ps1`）；也可以用环境变量
  `CECPPT_FONT_REG` / `CECPPT_FONT_BOLD` 指向字体文件；缺字体时量宽会降级估算。
- 渲染 QA（`scripts/render.sh`）只在 **macOS + Microsoft PowerPoint** 下可用：
  PowerPoint 导出 PDF → PDFKit 转 PNG。Windows 用 `scripts/render.ps1`。
  没有 PowerPoint 也能生成 pptx，只是不能自动出图核对。

## 目录

```
cecport-ppt/
├── SKILL.md                  # 入口：规范、红线、流程（V2.2）
├── references/               # 10 篇细则：moves（招式与配额）/ design-spec / layout-grammar / page-patterns /
│                             # diagram-grammar / svg-diagram / typography-imagery /
│                             # replica-skeletons / noncard-fusion / workflow-qa
├── scripts/
│   ├── cec_lib.py            # 组件库：画布常量、header/footer、**分区衬底单元**（card / card_head /
│   │                         # card_in / img_card / card_bg_image）、rpoly 圆角多边形、
│   │                         # img_cover、原生 table()、字号与量宽 tw()
│   ├── cec_pages.py          # 14 个参数化页型（战略屋/公式树/KISS/尖顶柱/双鱼骨/行为公式/箭头甘特/KPI 拆解 + 数据看板/环形占比/蜂窝生态/分组轨/雷达画像/日历排期）
│   ├── cec_svg.py            # SVG → PowerPoint 原生形状
│   ├── cec_diagram_svg.py    # 鱼骨 / 飞轮 / 桑基 / 漏斗 SVG 生成
│   ├── audit_layout.py       # 复杂版面机械预检（越界/重叠/遮挡/字号/内边距/标记/字号分布/H 组织层候选）
│   ├── render.sh             # macOS QA 渲染（PowerPoint + PDFKit）
│   ├── render.ps1            # Windows QA 渲染
│   ├── install-fonts.sh      # 把包内 MiSans 装到 ~/Library/Fonts（macOS）
│   ├── install-fonts.ps1     # 同上（Windows，装到用户字体目录）
│   └── pdf2png.js            # PDF → PNG（JXA，零依赖）
├── assets/                   # 品牌素材：logo / 页脚 / 封面底图 / 61 个图标（深蓝版 + 白版成对）/
│                             # 水印；完整包另含 fonts/（MiSans）
└── examples/                 # 14 套样例的「联系表」预览图（看页型用，不含 pptx 源码）
```

## 发布包

GitHub Release 提供两个包，内容完全相同，只差字体：

| 包 | 体积 | 字体 |
|---|---|---|
| `cecport-ppt-skill.zip` | 约 21MB | 含 `assets/fonts/` 的 MiSans |
| `cecport-ppt-tier2.zip` | 约 11MB | 不含，需自备 MiSans |

tier2 仍带 `install-fonts.sh/.ps1`，但包内没有字体目录；脚本会先检测并提示改用含字体包或自行安装 MiSans。

两个包都不含：

- `assets/img/` 的 14 张配图（约 23MB，夜仓 / 芯片微距 / SMT 产线等），需要时按
  `references/typography-imagery.md` 的图片规范自行生成或自备。
- `examples/` 里的整套 pptx 与可跑脚本（完整工作副本约 86MB）；包里只保留联系表，
  用来快速判断页型长相。
- 项目内的《版式研究总册》等研究稿：那是选型手册，不属于技能运行依赖。

## 快速上手

1. 读 `SKILL.md`：确认画布 13.333×7.5、边距 0.55、MiSans、蓝白配色 + 橙强调、
   **白卡是最基础的分区衬底单元（只是底，不是版式本身）**、**L1 白卡段落平铺页 ≤10% 且不连续**、
   L2 结构承载为默认、L3 视觉重心每 3–4 页一次；禁尖角、卡外只许图片与关系元素、同份 PPT 同正文字号。
2. 先判强度档与招式（`references/moves.md` §4 61 招）：并列优先 E1 标签行清单 / E2 图标网格 / E5 无框分栏 / E8 圆标分栏
   （**不默认摆卡阵**），时序用 B 类年表 / 阶段轨，层级用 C1 层带 / C2 战略屋，流向用 D 类鱼骨 / 桑基 / 泳道；
   页序表自检配额通过后再查 `references/page-patterns.md` 落几何。
3. 用 `cec_lib` 的 helper 落几何，不要自抄常量；字号直接写规范值（普通稿正文 14pt；密集参数稿可全本改用 Compact 10.5pt，见 `SKILL.md` §3）。
4. 生成后必须渲染目检：`bash scripts/render.sh deck.pptx qa 1400`，逐页看溢出 / 压字 /
   卡边被裁 / 尖角；复杂版面再跑 `python3 scripts/audit_layout.py deck.pptx` 做机械预检，
   然后按 `references/workflow-qa.md` §5.2 做一轮七项 AI 视觉评审（越界/重叠/遮挡/过小/拥挤/不平衡/结构空心与装饰堆砌）。

## 许可

内部品牌规范与素材归中电港（CECport）所有，仅限品牌内使用。
