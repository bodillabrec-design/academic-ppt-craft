# 原论文图表提取、科学重绘与去 AI 审美铁律（Figure Routing & Visual Taste）

本手册规范 PPT 中所有视觉素材的**提取、提纯、科学重绘与反 AI 质感审查**，与 `scripts/extract_paper_assets.py`、`scripts/extract_theme.py` 及 `scripts/slide_primitives.py` 配套使用。

---

## 一、原论文图表提取与白底提纯（优先使用真图！）

评委对**原论文真实实验装置照、显微序列帧、实测波形图**的信任度远高于重画的概念示意图。只要用户提供了 PDF 论文或 Word 初稿：

1. **一键探测并导出高清素材清单**：
   ```bash
   python3 <SKILL_DIR>/scripts/extract_paper_assets.py \
     /path/to/paper.pdf /path/to/scratch/paper_assets
   ```
   - 脚本会自动提取内嵌位图、识别每页 `Figure X / 图 X` 题注、按近白阈值（`RGB >= 246`）将灰底扫描边提纯为 `#FFFFFF` 纯白并裁除多余空白边，生成 `assets_manifest.json`（含每张图的像素尺寸、宽高比 `aspect` 与推荐版式类别 `layout_class`）。
2. **矢量图 / 复合拼版图的局部无损裁剪（`--crop`）**：
   - 许多 LaTeX 编译的 PDF 论文中，原理框图与实验曲线是原生矢量路径而非内嵌位图，或整张 `Figure 3` 包含 `a–f` 六个子图、直接塞进单页字太小。
   - 此时先渲染单页预览定位归一化坐标 `page:x0,y0,x1,y1[:name]`（`0.0~1.0`），再用 `--crop` 以 **360 DPI** 单独裁出所需子图并自动提纯白底：
     ```bash
     python3 <SKILL_DIR>/scripts/extract_paper_assets.py \
       /path/to/paper.pdf /path/to/scratch/paper_assets \
       --crop "4:0.06,0.10,0.94,0.46:fig3_sub_ab" \
       --dpi 360
     ```
3. **宽幅多联图拆行高填充（`fill_ratio >= 70%–95%`）与四角残字净边**：
   - 论文或 Word 初稿中的 4–5 联横排长条图（`ar > 3.0`）严禁整条硬塞进单栏常规框（会导致 `<60%` 空框漂小图，`SlideDeck.lint()` 直接报错拦截），必须按子图逻辑拆分为上下两层高填充大图，并裁除原图自带的灰色小字表头；
   - 局部裁切拼版子图时，`extract_paper_assets.py --crop` 默认启用 `strip_corner_sublabel()` 自动检测并抹白左上角被白边隔离的半截残余序号（如 `a.`、`b.`、`d.`），出图后仍须目视复核四角干净无残字。
4. **绝对锁定原生宽高比（`0.00%` 变形红线）**：
   - 一律通过 `Slide.add_figure(box, img_path)` 插入图片——该原语自动按原图真实像素宽高比在目标槽位内居中缩放并写入 `<a:picLocks noChangeAspect="1"/>`，严禁手动拉伸填满字框。

---

## 二、缺失配图时的按图类科学生成准则

当用户仅提供文字初稿或需要新增跨论文总览图、定位象限图、核心方程时，严禁用粗糙色块硬凑，按图类分治：

1. **定量曲线、二维研究定位象限（`RW-02`）、消融柱状图 $\rightarrow$ 用 `matplotlib` 按发表级规范生成（300 DPI）**：
   - 运行前设置 `MPLCONFIGDIR=/tmp/mpl_cfg`；
   - **四边封闭细黑科学坐标轴**（`linewidth=1.1`，不删上/右框线），刻度朝内（`xtick.direction='in'`, `ytick.direction='in'`），纯白背景（`facecolor='#FFFFFF'`），无杂乱背景网格；
   - 图内字号放大至适合投影阅读（轴标题 `12–13 pt` 加粗，刻度与无框图例 `10.5–11.5 pt`），英文/数字用 `Times New Roman` 或 `Arial`，中文用 `Songti SC` / `STHeiti`。
2. **控制框图、多层物理界面剖面、无描边学科交叉图（`RQ-02`）$\rightarrow$ 高清矢量/Matplotlib 几何绘制**：
   - 控制系统图使用标准工程方块、求和节点 `⊗` 与清晰信号箭头（黑白细线配极少量 `#02549D` / `#C00000` 主支路区分）；
   - `RQ-02` 三学科交叉韦恩图使用**无描边半透明柔色圆叠加**（`alpha=0.22, edgecolor='none'`），绝不用粗黑铁丝圈切穿文字。
3. **核心数学模型与目标函数（`METH-01`）$\rightarrow$ 纯白底无框公式渲染**：
   - 使用 `matplotlib` MathText/LaTeX 在纯白透明底上渲染带右对齐编号 `(1) (2)` 的标准衬线数学公式图片嵌入槽位，**严禁在公式外再套一层死板灰框或用纯文本 ASCII 拼写上下标**。

---

## 三、主题提取与双内置标杆色板

1. **用户提供了参考 `.pptx` 时**：
   ```bash
   python3 <SKILL_DIR>/scripts/extract_theme.py \
     /path/to/reference.pptx \
     --out /path/to/scratch/custom_theme.json \
     --logos-dir /path/to/scratch/theme_logos
   ```
   提取参考模版的真实主色、强调色、中英文字体及校徽/院徽图片，传给 `Theme.from_json()`，同时**强制保留 `#FFFFFF` 纯白卡片内底与 `v4` 大字号阶梯**。
2. **用户未提供参考 `.pptx` 时**：
   - 默认加载 `themes/nsfc_blue.json`（国自然/人才与学位答辩经典标杆风：`#02549D` 学术深蓝 + `#C00000` 学术正红 + `#000000` 纯黑细圆角框）；
   - 若为红系校徽院系答辩，可选用 `themes/crimson_red.json`（`#A5300F` 学院暗砖红主色 + `#02549D` 深蓝辅色）。

---

## 四、“去 AI 味”六条绝对禁令（出图目视必查！）

在 `render_slides.py` 导出预览图并逐页目视检查时，一旦发现以下任一“AI 前端网页味”特征，立即回炉修正：

1. **禁浅色/灰色死框**：严禁任何浅灰（`#F8FAFC` / `#F1F5F9`）、浅蓝（`#EBF3FB`）、浅粉（`#FDF2F2`）背景卡片或深灰标题胶囊；全页除实心主色胶囊与横幅外，所有框体内部必须是 **`#FFFFFF` 纯白**。
2. **禁 CSS 左竖色条（`border-left`）**：严禁在页标题左侧、导语左侧或模块内部加网页引用块式的粗竖条。
3. **禁贯通上下的分栏竖分割棍**：分栏靠 `0.35–0.58 in` 的充足留白间距与显式流向箭头（`➔`）自然组织，绝不在两栏中间画顶天立地的灰竖线。
4. **禁双横线叠罗汉**：三线表与封闭坐标轴上方严禁再拉满屏彩色下划线小标题。
5. **禁孤立悬浮模块（缺视觉引导）**：多模块页面严禁把几个框干巴巴摆在画布上而无任何流向关系，必须用燕尾箭头 `➔`、协同加号 `➕` + 下推导箭头 `⬇` 或反向支撑箭头 `⬅` 讲清模块间的逻辑流向。
6. **禁小字号塞满段落**：严禁把正文缩小到 `11–15 pt` 去塞 Word 长自然段；超长文案一律提炼为 `17–20.5 pt` 短语，细节移入 `Speaker Notes`。
