---
name: cecport-ppt
description: 把任意 PPT/Word/PDF/图片等材料重排制作为中电港 CECport 品牌风格的原生可编辑 PPTX（咨询报告信息图风、按内容关系选版式骨架、架构/流程/数据图型、大字与图片处理、MiSans、蓝白配色加橙色强调）。当用户要求把 PPT 或其他文件做成中电港风格、中电港汇报/宣传/方案演示美化重排时使用。不适用于与中电港品牌无关的通用美化，也不是只改配色不动版式的机械换肤。
---

# 中电港风格 PPT 制作

**V1.1（2026-12-12）**：新增 8 类非卡骨架与「融合语法」——图形管关系、卡片管秩序，一页只允许一处不规整。
新增 `references/noncard-fusion.md` 与两套实渲染样例；修正大面积浅底对比不足（`TINT2` 不得压页底）。

**V1.1 修订 R9（2026-12-14，用户拍板）**：**卡外只许图片与关系元素**——白卡之外/压卡边的元素只能是①图片、②白卡之间的关系元素（连线箭头、贯穿锚条、阶段轨、编号胶囊、色块标签、轴与刻度）；**纯文字不得独立充当关系元素**。细则见「关键红线」。

**V1.1 修订 R7（2026-12-13，用户拍板）**：**大量数据表单优先用原生表格**——`cec_lib.table()`
产出 `a:tbl` 真表格（双击可改行改列、可粘数据），表头深蓝 `NAVY` 白字、数据行 `TINT`/`WHITE` 交替底、
`HAIR` 发丝线；表格无圆角，圆角外观由外层白卡提供，**不要再用形状拼表**。样例 `examples/table_study/`（2 页）。

**V1.1 修订 R5（2026-12-13）**：参考稿高保真复刻骨架收编——`scripts/cec_pages.py` 八个参数化页型
（战略屋 / 公式拆解树 / KISS 复盘 / 三尖顶柱 / 双向鱼骨 / 行为公式 / 箭头甘特 / KPI 拆解），
几何贴原稿、色彩字体守本规范；新增 `references/replica-skeletons.md` 与样例 `examples/replica_study/`（十二套）。

**V1.1 修订 R2（2026-12-13，用户拍板，覆盖同层级旧规）**：
1. **白卡是内容块的默认底**。原话「内容块都是有白色卡片底的，图表和其他元素都在白底卡片上」。
   粒度＝**混合：图表整块一张卡、文字分块各自一张卡**。旧规「每 3–4 页至少 1 页零卡」「有更轻结构就不用卡」「卡片不是默认容器」**作废**。
   骨架多样性仍然要（关系→骨架先行不变），但骨架落在白卡之上，而不是用「去掉卡」来制造变化。`noncard-fusion.md` 降级为可选参考。
2. **有机形态图型走 SVG → 原生形状管线**（`scripts/cec_svg.py` + `scripts/cec_diagram_svg.py`）。
   鱼骨/飞轮/桑基/漏斗这类手摆 MSO_SHAPE 摆不好的，改用 SVG 生成再转 `prstGeom`/`custGeom`，文字仍是可编辑文本框。

把杂乱材料**重排**为中电港品牌演示稿：不是解包换色，而是用 python-pptx **从零直建原生可编辑 PPTX**（形状/文本/真图表，客户双击即改；装饰用 PNG 图标）。视觉为咨询报告信息图风——浅灰白底、**骨架先行**（色带/分栏/年表/分层/同心/分屏/矩阵）、卡片分级、高饱和蓝阶、橙色点睛。

## 三条铁律

1. **文案保真**：不删减、不增义、不造事实；数字、专有名词、承诺表述一字不动。允许归纳小标题、重组呈现顺序。每页生成后做文本自检（原文事实点全部可在新页找到）。
2. **原生可编辑**：正文/形状/流程图一律 python-pptx 对象；只有图标和不可重建的原图用图片。禁止整页位图、禁止 HTML 转 PPTX 当交付。
3. **每页必过 PowerPoint 实开渲染 QA**，不能只看脚本不报错。终审只信 PowerPoint 通道（Keynote 字体度量与避头尾有差异）。

## 参考文档（按需读，勿凭记忆）

- 设计规范与版面铁律：[references/design-spec.md](references/design-spec.md)
- **版式语法与选型（先关系→骨架→容器；10 类骨架 + 卡片 0–4 级 + 反模式）**：[references/layout-grammar.md](references/layout-grammar.md)
- **架构图 / 流程图 / 数据页（层带、三角、泳道、阶段轨、KPI 墙、排名条、趋势线、矩阵；含反模式）**：[references/diagram-grammar.md](references/diagram-grammar.md)
- **大字与图片（字号五级 + 幽灵字 + 七种图片处理 + 图片 QA）**：[references/typography-imagery.md](references/typography-imagery.md)
- **有机图型 SVG 管线（V1.1-R2：鱼骨/飞轮/桑基/漏斗；SVG→原生形状；PowerPoint 手工转形状实测结论）**，**§8 D2 外部图引擎（V1.1-R3）**、**§9 D3 与解析器扩展（V1.1-R4：use/clipPath/渐变降级/文字旋转、圆周文字朝向、旭日可用弦图慎用）**：[references/svg-diagram.md](references/svg-diagram.md)
- 非卡骨架与融合语法（V1.1，**R2 起降级为可选**：白卡已是默认底，本篇只在明确要「破格一页」时参考）：[references/noncard-fusion.md](references/noncard-fusion.md)
- 页型打法与图表/XML 技术细节：[references/page-patterns.md](references/page-patterns.md)
- **参考稿复刻骨架（V1.1-R5：八页型参数化组件 cec_pages、几何常量、形状坑、收编验证）**：[references/replica-skeletons.md](references/replica-skeletons.md)
- 接单流程、多格式输入解析、渲染坑、QA 与交付：[references/workflow-qa.md](references/workflow-qa.md)
- 完整可跑样例在 `examples/`：`p11_vmi_swimlane/` 是三角色泳道+双层信息流/物流流程图（穿线标签、斜线旋转标签、原生竖排），做流程页先照它改；`layout_skeleton_demo/` 是 10 页骨架演示（封面 / 目录 / 概况 / 年表 / 层带 / 同心 / 分屏 / 矩阵 / 阶梯 / 卡片语法，**V1.1 起字号已升到规范：正文 14pt、小标题 15–20pt、数字 48pt**，可直接当字号与几何参照；大字与图片仍看 type_image_study），做整本版式规划先看它；`type_image_study/` 是 6 页大字与图片研究（72pt 封面 / 240pt 幽灵字 / 照片+白色纸片+50pt 三数字+96pt 大字 / 去底产品 / 三列图片带 / 五级字号阶梯），做封面、数据页、图片页先看它；`diagram_study/` 是 6 页架构/流程/数据研究（分层带 / 三角架构 / 阶段轨+交付物 / 三角色泳道 / KPI 墙 / 排名条+趋势线），做架构、流程、数据页先看它；
  **`noncard_study/` 是 8 页非卡骨架研究**（沙漏对顶 / 层级塔+地基 / 冰山追问链 / ∞ 双环 / 等距描边巨字 / 气泡星群 / 透视立牌 / 纸堆目录），页面「不想再用卡」时先看它，所需 helper（`txt` / `vtxt` / `poly` / `trap` / `ring` / `node` / `pill` / `ghost_c` / `note` / `demo_tag` / `wm_icon` / `outline_numeral`）**V1.1 起已全部收编进 `cec_lib`**，页面脚本直接 import，不要再各自重抄；
  **`fusion_study/` 是 6 页融合页研究**（卡阵+破格重心 / 看板栅格零卡 / 曲线主轴+等宽卡行 / 巨字+对比矩阵 / 卡片当节点+箭头穿线 / 半版截图+能力卡），要「丰富但规整」时先看它；
  **`newdiagram_study/` 是 8 页新图型研究**（鱼骨根因 / KISS 四象限 / 营收公式树 / 业务飞轮 / 漏斗×阶段轨 / 叙事+能力堆叠 / 路线图泳道 / 一屏三层看板），需要非常规图型时先看它；**其中鱼骨/飞轮/漏斗的手摆版本已被 `svg_diagram_study/` 取代，不要再照抄手摆几何**。
  **`svg_diagram_study/` 是 4 页有机图型研究（V1.1-R2）**（鱼骨因果 / 增长飞轮 / 桑基流向 / 曲边漏斗），全部白卡底、全部 SVG 转原生形状，做鱼骨/闭环/流向/转化页先看它。
  **`whitecard_study/` 是 3 页白卡粒度样板（V1.1-R2）**（一屏三层看板 / 四层四卡文字分块 / 鱼骨整块卡），确定「图表整块 vs 文字分块」时先看它。
  **`d2_diagram_study/` 是 3 页 D2 外部引擎研究（V1.1-R3）**（ELK vs TALA 同源对比 / 判定分支+虚线回退 / 多对多交叉链路），附 `d2/*.d2` 源码，连线复杂到手摆会翻车时先看它。
  **`d3_diagram_study/` 是 2 页 D3 图型研究（V1.1-R4）**（弦图 / 旭日图），附 `d3/gen.js`，首次运行自动装 d3+jsdom；要圆周/层级图型先看它，注意 §9.4 的选型结论。
  **`replica_study/` 是 8 页参考稿高保真复刻（V1.1-R5）**（战略屋 / 公式拆解树 / KISS 复盘 / 三尖顶柱 / 双向鱼骨 / 行为公式 / 箭头甘特 / KPI 拆解），脚本只留内容数据、几何全在 `cec_pages.py`；要「照着某页参考稿复刻」或要这八种页型时先看它，打法与坑见 `references/replica-skeletons.md`。
  每套样例都配了 `contact_*.png` 联系表，选型时先看联系表再决定读哪份脚本。
  **十二套样例都能就地跑通**（V1.1-R5，`d2_diagram_study` 需已装 `d2`；`d3_diagram_study` 首次自动 npm 装依赖）：脚本自动把技能 `scripts/` 加进 `sys.path`、assets 回落到技能自带 assets、输出写到脚本同级。把脚本复制进自己工程时，与 `cec_lib.py` 同级即可优先用工程版。
- 品牌素材在 `assets/`：logo、官方页脚、封面/封底装饰、Tabler 图标库（深蓝版 icons2/、白版 icons2w/）。
  - **封面底图首选 `cover-clean.jpg`**（2026-10-18 用户提供）：32:9→16:9 官方弧线装饰版，左上自带 logo 与股票代码，**左侧大片留白且无烤死标题**，可直接在左侧排标题。旧 `cover-bg.jpeg` 烤死了英文主标题与合作伙伴 logo，套标题会压字，仅在需要官方原版封面时用。
  - 封底可用同一张 `cover-clean.jpg` 作书档呼应；`closing-bg.png` 为淡电路纹理（近白底，直接铺在 BG 上会有色差，需先抠白转 alpha）。

## 环境

- python3 + `python-pptx`（1.0.2）+ Pillow；macOS 渲染需 Microsoft PowerPoint；Windows 端用 PowerPoint 或 WPS。
- 字体 MiSans（客户机未装时随交付附字体文件并提示）。
- 所有 osascript/PowerPoint 渲染调用在沙箱环境内都需关闭沙箱执行。

## 工程初始化

每个任务建独立工程目录（优先用户工作目录下，不要只放 /tmp——临时目录会被系统回收）：

```bash
SKILL_DIR="<本技能绝对路径>"
WORK="<用户工作目录>/重排工程"        # 或 /tmp/cec-job-<名>
mkdir -p "$WORK"
cp "$SKILL_DIR/scripts/cec_lib.py" "$WORK/"
cp -R "$SKILL_DIR/assets" "$WORK/"
```

写 `build_<页名>.py`，`import cec_lib as C` 即可。cec_lib 按「同级 assets → ../assets → cwd/assets」自动定位素材。

## 组件库速查（scripts/cec_lib.py）

- 页面：`new_deck()` / `new_page(prs, bg=BG, decor=True)`（可整页白底/关闭装饰）/ `header(slide,标题,kicker)` / `footer(slide,页码,total)` / `band_header(slide,标题,kicker)`（深色顶带+白 logo）
- **版面骨架**：`full_band` 满版色带 / `columns` 无框分栏（返回列坐标）/ `figure_band` 数字带 / `timeline_matrix` 年表矩阵 / `staircase` 阶梯 / `concentric` 同心环 / `hub_spoke` 中心辐射 / `layer_bands` 分层体系 / `vs_split` 分屏对比 / `matrix_table` 矩阵表
- **架构/流程/数据图型**：层带、三角架构、泳道、阶段轨+交付物、KPI 墙、排名条、趋势线、矩阵表；选型与几何见 `references/diagram-grammar.md`，可跑样例 `examples/diagram_study/`
- **参考稿复刻骨架（V1.1-R5，scripts/cec_pages.py）**：`strategy_house / formula_tree / kiss_review / pillar_peaks / fishbone_dual / behavior_formula / gantt_arrows / kpi_breakdown` 八页型，内容传参、几何常量内置、颜色走字符串键；复刻参考稿或要这八种页型时直接调，勿重抄几何；详见 `references/replica-skeletons.md`
- **有机图型（V1.1-R2，scripts/cec_svg.py + scripts/cec_diagram_svg.py）**：`svg_draw(slide, svg文本, x, y, w)` 把 SVG 落成原生形状；`cec_diagram_svg.fishbone / flywheel / sankey / funnel` 直接产 SVG。坐标约定：**viewBox 用点为单位（`0 0 w_in*72 h_in*72`），SVG 里的 font-size 数值就等于最终 pt**。详见 `references/svg-diagram.md`。**外部图引擎 D2（V1.1-R3）**：`d2 --pad 20 x.d2 x.svg` 出 SVG 再 `svg_draw`；解析器已支持剔背景、展开 marker 箭头、`text-bold` 类、按外接矩形自适应字号（`drop_bg` / `autofit_text`）。分支/回退/多对多交叉用 D2，规整层带仍手摆
- **卡片分级**：`card_flat`（L1 轻卡，无边框无影）/ `card`（L2 标准卡）/ `card_tab`（L3 标签卡）/ `card_color`（L4 色卡）/ `card_num`（外挂编号卡）；选择规则见 layout-grammar §3
- 卡内组件：`card_title(...)` / `icon_title(..., icon名)` / `tag` / `chip` / `badge`
- 线条与眉标：`hrule` / `vrule`（发丝线）/ `eyebrow`（字距 120 的小字眉标）/ `tw(text, pt, bold)`（真实字重量宽，复核溢出）
- **大字与图片**：`ghost_text(...)` 幽灵大字（自动 alpha）/ `img_cover(...)` 按框裁切满铺 / `img_contain(...)` 完整放入（去底产品、证书、截图）
- **原生表格**：`table(slide,x,y,colw,rows, head=True, rh=0.44, hh=0.52, fs=13, aligns=['l','c','r'], bold_col0=True)`（`colw` 列宽英寸列表、`rows` 首行即表头、行高只是下限）；数据行数 ≥8 或列数 ≥4 的**大量数据表单**才用它，4 行以内的对照仍用卡片/分栏。表头自带同色竖边（否则相邻深色填充在渲染里露 1px 抗锯齿缝）
- 文字：`add_text(slide,x,y,w,h, paras, anchor=)`；段落 dict 支持 `runs / align / line_spacing`；run 用 `R(文本, 字号, 粗体, 颜色)`
- 形状：`add_rect(..., fill, line, shape=MSO_SHAPE.XXX, radius, shadow)`；`add_line` / `add_line_xy`；`add_icon(slide, 名字, x, y, 尺寸, white=True)`
- 装饰：`set_gradient(形状, c1, c2, angle)`（只用于蓝→橙装饰细线）；`soft_shadow(...)`；`card_shadow(形状)`（外卡专用轻投影，卡内元素禁用）；`fill_alpha(形状, 百分比)`；`tag(...)` 保税/完税类胶囊；`badge` / `chip` / `icon_chip`
- 圆角：`rr(w,h,r)` 把绝对英寸换算成 adjustments 比例（必须换算！）；常量 `R_CARD=0.10 / R_BOX=0.08`，细则见 design-spec §6
- 流程图：`set_dash(线)` / `set_arrow(线, head=, tail=)`（tail 在画线终点）；泳道 `dashed_box(...)` / `lane_title(...)`；穿线标签 `line_pill(cx,cy,w,文字,号,rot=)`（白胶囊+同色描边，可沿线旋转）、`vlabel(cx,cy,文字,color=)`（原生 eaVert 竖排+白底框压线），打法见 page-patterns §8.3
- 色板常量：`NAVY BLUE SKY MIST`（4 级蓝）、`ORANGE ORANGE2 TINT_OR`、`INK SUB MUTE`、`TINT TINT2 BG CARD HAIR WHITE`
- 画布 13.333×7.5 in，左右页边距 ML=MR=0.55

## 工作流

1. **接单解析**：拿到输入先全文提取文字与媒体（方法见 workflow-qa）。列清单——总页数、每页事实点、数字、页型初判（按关系：主张/目录/并列/时序/分层/对比/矩阵/流程/地图/图文/封底）、烤在图里改不了的位图清单。
2. **判关系 → 选骨架 → 定字号/图片/图型 → 按白卡粒度落位**：先列一张页序表（页号 / 这页要证明什么 / 3–6 条事实 / 关系 / 主骨架 / 字号重心 / 图片处理 / 图型 / 卡片粒度），按 layout-grammar §1 定骨架，按 typography-imagery §1–§3 定 D1/D2/大字数字/图片语言，按 diagram-grammar §0 定架构/流程/数据图型，有机形态按 `svg-diagram.md` 走 SVG 管线；并按 §4 检查整本节奏（每 3–4 页至少 1 次大字时刻、连续两页不重复同一主骨架）。
   **白卡粒度（V1.1-R2）**：一张完整图表（含其标题、坐标轴、图例、注脚）＝一张卡；并列的文字块＝各自一张卡。骨架仍然多样，但都落在白卡上。骨架定了再对照 page-patterns 落几何，不先摆卡再塞内容。
3. **建工程写脚本**：可一个 build_all.py 出全本，也可分批 build；同一套 cec_lib 保证全本无色差。素材缺图标时从 Tabler 补（page-patterns §11）。
4. **渲染 QA**：`bash scripts/render.sh 成品.pptx qa_out 1600`（macOS）或 `powershell -File scripts/render.ps1 ...`（Windows）。逐页目检，重点查信息分区、溢出、压页脚、修复弹窗；另查连续同骨架、一页多组同级卡、卡内套卡（方法见 workflow-qa）。
5. **交付**：成品放用户工作目录，用 `present_files` 交付 pptx，渲染图/联系表用 `<RichMediaCard>` 展示；附烤色位图清单、字体提示；不覆盖原文件；中间产物不堆进交付目录。

## 关键红线（详见 references）

- **白卡是内容块的默认底**（V1.1-R2，覆盖旧「零卡」规）：内容块一律有白卡底，图表和其他元素都画在白卡上。粒度＝**图表整块一张卡、文字分块各自一张卡**。卡内不套卡，色卡一页最多一块，连续两页不重复同一主骨架。变化靠骨架与字号，不靠去掉卡。
- **圆周与层级图型走 D3**（V1.1-R4）：旭日图两层体系一次看清，值得用；弦图节点少于 8 个时可读性低于矩阵表，别用。圆周标签必须判总旋转角补 180 否则倒立，图上用短名、全称放文字卡。
- **连线复杂就别手摆**（V1.1-R3）：判定分支、回退环、≥8 条关系的多对多交叉，用 D2 出 SVG 再转原生形状；规整层带、矩阵、KPI 仍手摆更好看。外部 SVG 必须开 `autofit_text`，否则换 MiSans 后文字会撑破色块。
- **有机形态别硬摆**（V1.1-R2）：鱼骨、飞轮环形箭头、桑基流带、曲边漏斗用 `cec_diagram_svg` 出 SVG 再 `svg_draw` 转原生形状；手摆 MSO_SHAPE 只适合规整几何（卡片/条带/矩阵/层带）。
- **图形与卡共享栅格**：图形的中轴或顶底至少一条与卡片栅格对齐；卡内规整、卡间丰富。
- **大面积底色必须与页底分得开**（V1.1）：`TINT2 #F2F7FC` 与 `BG #F3F5F8` 对比仅约 1.02，只能用在白卡之上；压页底的浅底一律用 `TINT #E7F0F8`。KPI 带首选无底，靠竖发丝线 + 底部收口线分组。
- **量宽前先确认字体可用**（V1.1）：`cec_lib.font_ready()` 返回 False 说明本机没有 MiSans，`tw()` 会降级为估算并打印一次警告，此时的量宽结果不可作终审。装 MiSans 到 `~/Library/Fonts`，或设 `CECPPT_FONT_REG` / `CECPPT_FONT_BOLD` 指向字体文件。
- **大数字必须连单位一起量宽**（V1.1）：`tw(数字)+tw(单位) < 栏宽`，否则单位会被右侧元素切掉。幽灵巨字垫底至少露出 70% 字高，且不压正文。
- **架构/流程/数据页先选图型，不要先摆卡**：分层用层带、一核三支点用三角/辐射、多角色用泳道、线性步骤用阶段轨、单点用 KPI 墙、排名用横条、趋势用带轴折线、多维用矩阵；详见 `diagram-grammar.md`。架构图连线不带箭头，流程图箭头必须有起终点，数据图必须有零基线/单位/来源。
- **每页至少两个字号层级，相邻层级差 ≥1.5×**；每 3–4 页至少一次“大字时刻”（D1/D2/大数字/幽灵字）。整页 9.5–12pt 只有 26pt 标题，视为不合格。
- **骨架基元默认值已符合规范**（V1.1）：`timeline_matrix / layer_bands / vs_split / matrix_table / concentric / hub_spoke / staircase / figure_band` 的正文默认 14pt、小标题 15–18pt，直接调用即合规，不要再手动传 9.5–12pt 把它们压回去。内容超出承载量时改几何或减条数，不靠缩字号解决。
- **图片不套卡**：照片用满版/半版/白色纸片，产品用去底，截图裁切；图片本身是内容，不再加圆角和投影。单图占版 ≥40% 才值得放大，否则缩小或删掉。
- **logo 与页脚线是保护区**：任何图片/色块/幽灵字不得进入 `x≥10.55, y≤1.00`；满版图/纸片从 `y≥0.90` 起；纸片/色块/图片止于 `y≤7.02`，不得盖住 footer 线或页码。
- 蓝色只用 4 级 `#0057C8 / #1478E0 / #4599F0 / #6AAEF3`，最浅也不许发灰；大面积强调色只有橙 `#E86F0B`，橙不压暗。
- 形状一律纯色；同一图的数据块不得混“深浅纯色色块 + 渐变色块”；渐变只允许蓝→橙装饰细线或全图统一语言。
- **图形不得出现尖角（2026-12-13 全局硬规）**：自绘多边形（箭带、鱼骨脊、尖顶柱、屋顶、轴箭头、折叠线节点）一律走 `rpoly()` / `_rp()` 倒圆；带尖头的预设形状（`PENTAGON` / `CHEVRON` / `ISOSCELES_TRIANGLE`）不再当尖角用。半径档：箭带 0.07、鱼骨脊与尖顶柱 0.10、屋顶 0.12、轴箭头与扇形 0.05、默认 0.08；`rpoly` 自带 45% 边长收缩，尖角不会过切。例外只有两处：希腊柱 20 顶点 45° 切角轮廓（逐点倒圆会糊成气泡）、扇形圆心支点。
- **阶段轨/箭带用 `_arrow_band()`**（圆角自绘，`adj` 语义＝箭尖进深 ÷ 带宽，与预设一致），不再用 `PENTAGON + gap` 拼接；长流程见 page-patterns §8.1。
- **大量数据表单用原生表格**（V1.1-R7）：行数 ≥8 或列数 ≥4 的规格表/明细表/参数表用 `table()`，表头 `NAVY` 白字、数据行 `TINT`/`WHITE` 交替、`HAIR` 线、`MiSans` 13pt（12 行以上可 12.5pt）；表格无圆角，包在外层白卡里；少行对照不要做表格，走卡片。
- **卡外只许图片与关系元素（2026-12-14 全局硬规）**：落在白卡外或压在白卡边缘的元素，只允许两类：① 图片；② 白卡之间的关系元素——连线/箭头、贯穿锚条、阶段轨、编号胶囊、色块标签、轴与刻度。**纯文字不得独立充当关系元素**：阶段名、流程标签、"上游/下游/承接/交付"这类字若要表达卡与卡的关系，必须落进卡内、压在图片上，或垫在形状（胶囊/色带/标签块）里；不允许在卡间空白里裸放文字当连线。不属此限：页标题/眉标/副题、图注与页脚注、目录与章节页大字、以及"文本本身就是内容"的清单页。
- **关联项间距 < 非关联项间距**；多条记录必须做视觉分区（分隔线/贯穿锚条/卡片）。横向条形图标签右对齐贴柱基线，不加序号圆。
- 中文避头尾只走段落 `eaLnBrk/hangingPunct` + run 标 zh-CN；**绝不写 presentation 级 kinsoku 表**（PowerPoint 弹修复框）。
- logo/页脚用官方 PNG 原图，无效果；页脚坐标固定，任何元素不得压它。
