# cecport-ppt · 中电港风格 PPT 技能包（精简版 / Tier-2，约 10MB）

把任意 PPT / Word / PDF / 图片材料重排为中电港 CECport 品牌风格的原生可编辑 PPTX：
咨询报告信息图风，按内容关系选版式骨架，覆盖架构 / 流程 / 数据图型与大字图片页。

## 安装

把整个 `cecport-ppt/` 目录放进宿主环境的技能目录即可（目录名保持 `cecport-ppt`，
入口是本目录的 `SKILL.md`）。常见位置：

- 豆包 / 通用 Agent：`<agent_mode>/workspace/.user_skills/cecport-ppt/`
- Claude Code 等：`~/.claude/skills/cecport-ppt/`
- 自建 Agent：任意技能根目录，只要 `SKILL.md` 在该目录下

## 依赖

- Python 3.9+，`pip install python-pptx`
- 字体：MiSans（常规 + 粗体）。装到 `~/Library/Fonts`，或用环境变量
  `CECPPT_FONT_REG` / `CECPPT_FONT_BOLD` 指向字体文件；缺字体时量宽会降级估算。
- 渲染 QA（`scripts/render.sh`）只在 **macOS + Microsoft PowerPoint** 下可用：
  PowerPoint 导出 PDF → PDFKit 转 PNG。Windows 用 `scripts/render.ps1`。
  没有 PowerPoint 也能生成 pptx，只是不能自动出图核对。

## 目录

```
cecport-ppt/
├── SKILL.md                  # 入口：规范、红线、流程（V1.1-R9）
├── references/               # 9 篇细则：design-spec / layout-grammar / page-patterns /
│                             # diagram-grammar / svg-diagram / typography-imagery /
│                             # replica-skeletons / noncard-fusion / workflow-qa
├── scripts/
│   ├── cec_lib.py            # 组件库：画布常量、header/footer/card、rpoly 圆角多边形、
│   │                         # img_cover、原生 table()、字号与量宽 tw()
│   ├── cec_pages.py          # 八个参数化复刻页型（战略屋/公式树/KISS/尖顶柱/双鱼骨/行为公式/箭头甘特/KPI 拆解）
│   ├── cec_svg.py            # SVG → PowerPoint 原生形状
│   ├── cec_diagram_svg.py    # 鱼骨 / 飞轮 / 桑基 / 漏斗 SVG 生成
│   ├── render.sh             # macOS QA 渲染（PowerPoint + PDFKit）
│   ├── render.ps1            # Windows QA 渲染
│   └── pdf2png.js            # PDF → PNG（JXA，零依赖）
├── assets/                   # 品牌素材：logo / 页脚 / 封面底图 / 83 个双色图标 / 水印
└── examples/                 # 13 套样例的「联系表」预览图（看页型用，不含 pptx 源码）
```

## 本包不含什么

- `assets/img/` 的 9 张装饰照片（约 23MB，夜仓 / 芯片微距 / SMT 产线等），需要时按
  `references/typography-imagery.md` 的图片规范自行生成或自备。
- `examples/` 里的整套 pptx 与可跑脚本（完整包约 71MB）；本包只保留联系表，
  用来快速判断页型长相。
- 项目内的《版式研究总册》等研究稿：那是选型手册，不属于技能运行依赖。

## 快速上手

1. 读 `SKILL.md`：确认画布 13.333×7.5、边距 0.55、MiSans、蓝白配色 + 橙强调、
   白卡为默认内容底、禁尖角、卡外只许图片与关系元素。
2. 按内容关系选骨架：并列用卡阵、时序用年表 / 阶段轨、层级用层带 / 架构、
   流向用鱼骨 / 桑基 / 泳道，先读 `references/page-patterns.md`。
3. 用 `cec_lib` 的 helper 落几何，不要自抄常量；字号直接写规范值（正文 14pt）。
4. 生成后必须渲染目检：`bash scripts/render.sh deck.pptx qa 1400`，逐页看溢出 / 压字 /
   卡边被裁 / 尖角。

## 许可

内部品牌规范与素材归中电港（CECport）所有，仅限品牌内使用。
