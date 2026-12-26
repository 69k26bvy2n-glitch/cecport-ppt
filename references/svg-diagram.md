# 有机图型 · SVG → 原生形状管线（V1.1-R2，2026-12-13）

## §0 为什么有这条管线

手摆 `MSO_SHAPE` 在**规整几何**上很稳：卡片、条带、矩阵、层带、阶梯、横条图。
但在**有机形态**上吃力，实测三类翻车：

| 图型 | 手摆的问题 |
|---|---|
| 鱼骨 | 主骨太细、分支文字挤、大骨与小刺线宽分不开层级 |
| 飞轮 / 闭环 | 四个圆散着摆，箭头是小三角，没有"环"的感觉 |
| 桑基 / 流带 | 根本摆不出——变宽曲线带不是任何预设形状 |
| 漏斗 | `TRAPEZOID` 只能直边，腰身生硬 |

结论：**规整几何继续手摆，有机形态走 SVG**。

## §1 PowerPoint 能不能把 SVG 转成形状（实测结论）

**能。Mac 版可以，网上说"只有 Windows 能转"的文章已过时。**

实测环境：PowerPoint for Mac **16.115（构建 16.115.26110837）**。
路径：插入 SVG → 选中 → 功能区出现「**图形格式**」选项卡 → 最左侧「**转换为形状**」按钮。

实测素材：一张 SVG 内含 4 个图元（NAVY 圆角矩形 / ORANGE 圆 / SKY 三角 / BLUE 贝塞尔曲线）。
转换后选项卡变为「**形状格式**」，四个图元各自独立可选中、可改填充。保存后查 XML：

```
圆角矩形 11   prstGeom prst="roundRect"   fill=0057C8
椭圆 12       prstGeom prst="ellipse"     fill=E86F0B
任意形状 13   custGeom  1 path / 4 pts    fill=4599F0
任意形状 14   custGeom  1 path / 2 pts    fill=1478E0  line=1478E0
```

要点：
- **颜色逐个保留**，不是烤成位图。
- **能映射到预设形状的走 `prstGeom`**（圆角矩形、椭圆），不规则的才 `custGeom`。
- 贝塞尔曲线保真。
- 幻灯片里剩下的 `p:pic` 只有 logo，SVG 没有残留成图片。

所以：**任何能导出 SVG 的工具，产物都能进 PPT 变成可编辑形状**。

## §2 但交付不能靠人工点

每张图点一次「转换为形状」不可接受，也不符合"脚本直建"的工程约定。
因此 `scripts/cec_svg.py` 把那一步在代码里做掉，产物与 PowerPoint 自带转换器**同构**（已逐图元比对）。

```python
from cec_svg import svg_draw
made = svg_draw(slide, svg_text, x=0.85, y=2.44, w=11.72)   # h=None 时按 viewBox 比例
```

支持范围：

- 图元：`rect`(含 rx) / `circle` / `ellipse` / `line` / `polyline` / `polygon` / `path` / `g`(嵌套 transform) / `text`
- 样式：`fill` / `stroke` / `stroke-width` / `opacity` / `fill-opacity` / `stroke-opacity` / `stroke-linecap` / `stroke-dasharray`，支持 `style="..."` 内联与父级继承
- 变换：`translate` / `scale` / `rotate`(含中心点) / `matrix` / `skewX` / `skewY`，可嵌套
- 路径指令：`M L H V C S Q T A Z`（大小写皆可；`A`/`Q` 内部展开为三次贝塞尔）
- **`<text>` 转成真正的 PPT 文本框**，文字保持可编辑，不转曲；`text-anchor` 的 start/middle/end 用对齐+量宽实现

不支持（生成端不要产出）：`use` / `clipPath` / `mask` / `pattern` / 滤镜 / 渐变填充。

落形规则：
- 无 rx 的轴对齐 `rect` → `MSO_SHAPE.RECTANGLE`
- 带 rx 的轴对齐 `rect` → `ROUNDED_RECTANGLE`，adjustment = `rx / min(w,h)`
- `circle` / `ellipse` → `OVAL`
- 其余 → `custGeom` freeform（`moveTo` / `lnTo` / `cubicBezTo` / `close`）
- 开放路径自动 `fill="none"`，避免被默认填黑

## §3 坐标约定（最重要，别搞错）

**viewBox 用「点」为单位**：

```
viewBox = "0 0 {w_in*72} {h_in*72}"
```

这样：
- SVG 里 `font-size="14"` == 最终 PPT **14pt**
- SVG 里坐标 1 单位 == **1pt**

设计师按 pt 思考，不用换算。`cec_diagram_svg` 的四个生成器都遵守这个约定，
签名一律 `f(w_in, h_in, ...)`，内部自己乘 72。

## §4 四个生成器

```python
import cec_diagram_svg as D

D.fishbone(w_in, h_in, head, cats, spine_color=NAVY)
#   head: str 或 [行1, 行2]
#   cats: [(类别名, 色, [原因1, 原因2]), ...]  前一半向上、后一半向下
#   三级线宽：主骨 3.2 / 大骨 2.2 / 小刺 1.3；类别胶囊压骨端；小刺起点有圆点

D.flywheel(w_in, h_in, center, center_sub, nodes, ring_color=BLUE)
#   nodes: [(标题, 外圈说明, 色)]  顺时针
#   R = min(W,H)/2 - 节点半径 - 28，保证外圈说明不出血
#   弧段 padding：起点 asin(nr/R)+3.2°，终点再留 3.0° 给箭头

D.sankey(w_in, h_in, sources, targets, flows, opacity=0.52)
#   sources/targets: [(名称, 数值label, 色)]
#   flows: [(源序号, 目标序号, 权重)]
#   两端各自按权重堆叠，三次贝塞尔上下缘同曲率

D.funnel(w_in, h_in, stages, curve=0.30)
#   stages: [(名称, 数值, 单位说明, 色)] 自上而下
#   宽度按 smoothstep 收窄得到有机腰身；数值列在右侧，竖发丝线分隔
```

## §5 白卡粒度（V1.1-R2 用户拍板）

**内容块一律有白卡底，图表和其他元素都画在白卡上。**

- **图表整块一张卡**：一张完整图表（标题 + 图形 + 坐标轴 + 图例 + 注脚）共用一张卡。
  鱼骨、飞轮、桑基、漏斗、折线、横条图都属于这一类。
- **文字分块各自一张卡**：并列的文字块各自一张卡。四层业务体系 = 四张卡，不是塞进一张大卡。

典型组合：左侧图表大卡 + 右侧文字小卡列（见 `examples/svg_diagram_study/` P2、P4）。

旧的「每 3–4 页至少 1 页零卡」「有更轻结构就不用卡」**作废**。
骨架多样性仍然要，但靠骨架类型和字号层级制造，不靠去掉卡。

## §6 踩过的坑（都实测过，别重试）

1. **颜色对象传成裸 hex 会静默丢色**。`cec_lib.NAVY` 是 `RGBColor`，`str()` 得 `"0057C8"`（无 `#`）。
   早期 `_color()` 只认 `#` 开头，结果整根鱼骨的大骨、胶囊、圆点全部 `noFill` —— **形状在 XML 里几何完全正确，但渲染是空白**。
   已修：`_color()` 兼容裸 6 位/3 位 hex。写生成器时仍建议统一用 `cec_diagram_svg` 里的字符串常量。
   **排查手法**：渲染缺图形时，先查 `spPr` 下有没有 `a:solidFill/a:srgbClr`，不要先怀疑几何。
2. **竖柱不能套药丸圆角**（radius 0.5）——矮柱会变圆球。竖柱用 `rr(bwid, bh, 0.05)`。
3. **横向小值不能统一 `max(条高, ...)` 保底**——3%/6%/9% 会变成同样大的圆点。要显式给不等长阶梯。
4. **白卡内自动换行会断在中文词中间**（"服务量/产客户"）。说明文字按语义手动断行，每格行数保持一致。
5. `cec_lib.txt()` 的 text 参数是**字符串**（用 `\n` 分行），传 list 会 `AttributeError`。
5. 鱼骨小刺顺序：`k=0` 应贴近主骨，上下两侧都用 `f = 0.34 + k*0.28`。

## §7 QA

照常走 `scripts/render.sh` + PIL 切块放大 2–3 倍目检。SVG 管线额外查两项：

- **上色自检**（渲染前，脚本内）：遍历 `p:sp`，凡 `spPr` 既无 `a:solidFill/a:srgbClr` 又无 `a:ln/a:solidFill/a:srgbClr` 的几何图元，一律视为丢色，必须修完再渲染。
- **曲线保真**：桑基交叉处、飞轮箭头与弧的咬合、漏斗腰身，都要放大看有没有折线感或断口。
## §8 D2 外部图引擎（V1.1-R3，2026-12-13 实测接入）

**结论先说**：D2 只在「连线关系复杂、手摆坐标会翻车」时才用；规整层带仍然手摆更好看。

### 8.1 安装（网络是唯一门槛）

`brew install d2` 直连会失败两次：GitHub release 资产报 `HTTP2 framing layer`，
ghcr.io 的 portable-ruby 报 `HTTP/2 PROTOCOL_ERROR`。**必须换国内镜像**，实测中科大可用、清华不可用
（TUNA 没有 ghcr 布局的 `v2/.../blobs/sha256:` 路径，返回 404）：

```bash
HOMEBREW_NO_AUTO_UPDATE=1 HOMEBREW_NO_INSTALL_CLEANUP=1 \
HOMEBREW_ARTIFACT_DOMAIN=https://mirrors.ustc.edu.cn/homebrew-bottles \
HOMEBREW_BOTTLE_DOMAIN=https://mirrors.ustc.edu.cn/homebrew-bottles \
HOMEBREW_API_DOMAIN=https://mirrors.ustc.edu.cn/homebrew-bottles/api \
HOMEBREW_BREW_GIT_REMOTE=https://mirrors.ustc.edu.cn/brew.git \
HOMEBREW_CORE_GIT_REMOTE=https://mirrors.ustc.edu.cn/homebrew-core.git \
brew install d2
```

装到 v0.11.0（44MB）。**dagre / elk / tala 三个引擎都是 built-in，TALA 不需要额外授权。**

### 8.2 用法

```bash
d2 --pad 20 arch.d2 arch.svg      # 只取 SVG，不要 PNG
```

源文件里用 `classes` 定义样式，色值直接写中电港色板字符串；`vars.d2-config` 里设 `layout-engine`。
注意 `theme-id` 已 deprecated（改 `theme`），`elk-nodeNodeBetweenLayers` **不是合法 config key**，写了直接编译失败。

### 8.3 解析器为 D2 补的四件事（已进 `cec_svg`）

D2 的 SVG 用**内联属性**写 fill/stroke/font-size，不靠 CSS class，所以主体直接可读。但有四处必须处理：

| 现象 | 处理 | 开关 |
|---|---|---|
| 铺一张覆盖全画布的白底 `rect`（还有一个在 `mask` 里） | 面积 ≥90% viewBox 且填白/页底色的 rect 一律剔除 | `drop_bg=True` |
| 箭头在 `<defs><marker>` 里，`_walk` 跳过 defs 后箭头全丢 | 建 idmap，解析 `marker-end/start`，按 refX/refY + 末端切线角度展开成独立多边形 | 自动 |
| 粗体靠 `class="text-bold"` 而非 `font-weight` | class 里含 `text-bold` 即判粗 | 自动 |
| **框宽按 D2 自带字体算，换 MiSans 后文字撑破色块** | 找文字锚点的最小外接矩形，超宽就等比收字号（下限 0.72×） | `autofit_text=True` |

第四条是**静默故障**：XML 完全合法，只有渲染放大才看得见白字溢出橙块。凡外部工具出的 SVG 都要开 autofit。

### 8.4 选型：什么时候用 D2，什么时候手摆

| 内容关系 | 用什么 | 理由 |
|---|---|---|
| 3–4 层业务体系、全宽层带 | **手摆 `layer_bands`** | D2 出的是「大色块套小白片」，层标题挤在顶边，块面过重，不如全宽层带干净 |
| 判定分支 + 回退环 | **D2** | 菱形、虚线返工路径、正交绕行自动算，手摆要排十几条坐标 |
| 多对多交叉链路（≥8 条关系、有跨越整图的旁路） | **D2** | 避让与交叉是布局引擎的强项，手摆必翻车 |
| 鱼骨 / 飞轮 / 桑基 / 漏斗 | **`cec_diagram_svg`** | D2 不产有机形态，仍走自己的生成器 |

> 尖角口径：D2 的判定菱形、箭头 head 与 D3 的弦带节点保留引擎原几何，D2/D3 样例只作引擎研究；品牌业务稿使用前要换成圆角节点/圆角色块。`cec_diagram_svg` 生成的鱼骨尾鳍已加同色 round-join 描边收角。

**ELK vs TALA（同一份三层架构源码实测）**：ELK 出 684×614（宽高比 1.11），四个子块排成一行；
TALA 出 444×782（0.57），子块折成 2×2。**16:9 版面选 ELK**，TALA 会把图压成窄条、横向浪费一半卡片。

### 8.5 落位

D2 图按 `ratio = viewBox宽/高` 等比 fit 进白卡内的可用框，居中放置。
图的天然宽高比常常和卡片对不上（如 1.63 的图放进 12.23 宽的卡），
**这时改页面骨架而不是拉伸图**：左图大卡 + 右侧文字小卡列（见 `examples/d2_diagram_study/` P3）。

### 8.6 一个必踩的 import 坑

样例脚本把技能 `scripts/` 和脚本同级都插进 `sys.path` 时，**后 insert(0) 的排在前面**。
若先插 `_HERE` 再插技能路径，导入的是**技能里的旧 `cec_svg`**，
表现为「改了本地解析器但产物没变化」（箭头始终不出）。
正确顺序：先插技能路径，再插 `_HERE`；并且改完 `cec_svg` 立刻同步六份。

## §9 D3 与解析器扩展（V1.1-R4，2026-12-13）

### 9.1 解析器新增四项能力

| 能力 | 说明 |
|---|---|
| `use` 引用 | 解析 `href` / `xlink:href`，按 `use` 的 x/y 与 transform 递归展开被引用元素 |
| `clipPath` 裁剪 | `clip-path` 已加入 `_STYLE_KEYS`（**必须继承**，D3 写在父 `<g>` 上）。取裁剪区 bbox，Liang-Barsky 逐段裁；**完全在内的图元原样保留贝塞尔**，只有跨界时才离散成折线 |
| 渐变降级 | `fill/stroke="url(#grad)"` 取首个 `stop-color` 落纯色——SVG 侧不渲染渐变（技术限制，不是品牌禁令）；需要同色明度渐变时改用 PPT 原生形状 + `cec_lib.tone_gradient` |
| **文字旋转** | 从矩阵取 `atan2(b,a)`。SVG 绕锚点转、PowerPoint 绕框中心转，**必须按锚点补偿中心位置**再设 `rotation`，否则圆周标签会整体偏移 |

开放路径不填黑：`_has_fill` 按**当前图元**的 fc 判定（不是跨形状累积），落 `a:path fill="none"`。

### 9.2 D3 接入

```bash
npm i d3 jsdom --registry=https://registry.npmmirror.com   # 3 秒
node gen.js chord|sunburst 宽(in) 高(in) 目标.svg
```

jsdom 建 document，`d3.select(doc.body).append('svg')`，序列化 `outerHTML`。
坐标仍守 **1 单位 = 1pt**：想要最终 14pt，SVG 里就写 `font-size 14`，且**生成尺寸必须等于落形尺寸**，否则字号会被缩放。
D3 默认输出真 `<text>`，不转曲；arc/ribbon 出 `A`/`Q` 指令，解析器已支持。样例脚本首次运行会自动装依赖。

### 9.3 圆周文字的两个必踩坑

1. **切向文字会倒立**。`rotate(deg) translate(r,0) rotate(±90)` 之后，**总旋转角落在 90°–270° 时文字上下颠倒**。
   必须判总角度再补 180：
   ```js
   const rot0 = flip ? -90 : 90;
   const total = ((deg + rot0) % 360 + 360) % 360;
   const rot = rot0 + ((total > 90 && total < 270) ? 180 : 0);
   ```
   第一版没判，旭日图一半标签是倒的，缩略图还看不出来，放大才发现。
2. **外圈标签出血**。弦图 `R = min/2 - 50` 只够放 2–3 字；5 字全称（75pt）会冲出 viewBox。
   **图上用短名，全称放右侧文字卡**。旭日环带窄，标签一律走切向不走径向。

### 9.4 选型结论（实测，别照搬"高级图型=更好"）

| 图型 | 结论 |
|---|---|
| **旭日图** | **值得用**。两层业务体系一次看清，内环深→浅+橙、外环同色系浅一档，归属关系比层带更直观 |
| **弦图** | **节点少时不要用**。4 个板块的弦带互相交叉，读者追不动一条带子从哪到哪，信息可读性反而低于矩阵表。弦图要 8–12 个节点才发挥优势 |
| 中心文字 | 弦图中心被弦带穿过，**别在中心放字**，标题移到 `card_title` |

再次印证：**工具赢在算坐标，不赢在可读性**。图型选错，渲染再精确也没用。
