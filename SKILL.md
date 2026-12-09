---
name: academic-ppt-craft
description: >-
  End-to-end autonomous academic & engineering PowerPoint / PPTX production
  engine combining an 8-category × 20-recipe-card slide logic system with a
  solidified zero-gray-box OOXML visual engine (`v4` standard). Activate
  whenever the user provides academic paper(s) (PDF/docx), thesis reports, or
  research outlines (+ scientific questions / optional reference PPT) and asks
  to create, design, revise, de-AI-ify, or audit slides, PPT, PPTX, defense
  decks, proposal talks, group-meeting slides, or conference oral decks
  (做PPT、改PPT、学术PPT、论文转PPT、开题/中期/毕业答辩PPT、组会汇报、基金/人才答辩PPT、PPT去AI味).
---

# 学术与工程 PPT 端到端自主构建技能（`academic-ppt-craft` v4）

本技能由**两大正交部分**构成，将“从学术论文 + 科学问题到答辩级 `.pptx` 与逐页口播串讲稿”完整固化为确定性工程流水线：

1. **第一部分：PPT 八大页面组件逻辑（Slide Component Logic）**
   - 以单页为原子组件，将一切学术 PPT（单篇论文 Oral / 多论文开题·中期·毕业·基金答辩）归纳为 **8 大组件类 × 20 张标准版式配方卡（`BG-01` .. `PLAN-02`）**：
     `1. 研究背景类 (BG)` · `2. 综述与空白类 (RW)` · `3. 科学问题类 (RQ)` · `4. 研究目标与内容类 (ARCH)` · `5. 研究设计/解决方案类 (METH)` · `6. 成果展示类 (RES)` · `7. 结论与贡献总结类 (SUM)` · `8. 后续计划类 (PLAN)`。
   - 详见：
     - [slide-component-catalog.md](./references/slide-component-catalog.md)（20 张配方卡选型表、原图比例匹配规则、槽位字数上限与连接件规范）
     - [narrative-assembly-guide.md](./references/narrative-assembly-guide.md)（论文与科学问题三层校准、单篇/多篇标准卡组模板、证据边界与逐页口播稿规范）
2. **第二部分：代码级固化视觉设计引擎（Solidified Visual Engine，`v4` 标杆）**
   - 视觉品味不靠模糊提示词，而由零外部依赖原生 OOXML 排版引擎 [slide_primitives.py](./scripts/slide_primitives.py)、主题令牌（[nsfc_blue.json](./themes/nsfc_blue.json) / [crimson_red.json](./themes/crimson_red.json)）与 20 张已通过零误差校验的样板源码 [build_20_recipe_cards.py](./demos/build_20_recipe_cards.py) 直接锁死：
     - **答辩级大字号、提纲极简与零自辩脚手架词**：页标题 **`26.5–32 pt`** 加粗主色（右上角带院徽/校徽时使用 `mount_ls_header(..., logo_strip_path=...)` 硬锁标题右边界止步于徽标左侧 `0.16 in` 处，确保中英文大标题严格单行绝不撞 Logo）；**提纲页（Outline / TOC）仅放 `01–05` 单行粗体一级章节标题（`22–24 pt`），严禁附加黑色解释副文或括号备注**；胶囊/导语/横幅 **`18.5–22.5 pt`**，正文/要点/三线表 **`17.0–21.5 pt`**；严禁把大纲对位词（`（回应 RQ1）` / `(Addresses RQ1)`）、防御性自辩前缀（`Model Rigor:` / `Anti-Overfitting:` / `Strict Scope Rule:`）或叙事动机旁白（`2D Bridge: ... motivates ...`）印上幻灯片；重构既有答辩 PPT 时默认调用 `deck.clone_slide_from_pptx()` **`100%` 原样保留封面页与致谢尾页**，并核对尾页 `Appendix B1–Bk` 编号与实际备份页数完全一致；
     - **零孤词折行（“拐弯”）硬约束**：所有单行统计条、横幅、短要点与三线表单元格严禁在句末掉出 `>93%`、`dose`、`('18)` 等 1–2 个孤词折到第二行（`SlideDeck.lint()` 自动执行 `orphan_wrap` 告警，并拦截 `add_bullets()` 单条字符串内的裸 `\n` 伪圆点）；
     - **100% 零灰框 / 零浅色死框**：画布与所有容器内部强制 **`#FFFFFF` 纯白无填充**，仅用 `#000000`（`1.0 pt`）细圆角框配实心主色跨框胶囊（`add_ls_blue_frame`）或纯白破框标题（`add_ls_knockout_frame`）；
     - **显式模块间视觉引导**：多模块页面强制放置流向连接件——水平递进用燕尾箭头 `add_notched_arrow`（`➔`），双模块协同导出用 `add_plus_sign`（`➕`）+ `add_down_chevron`（`⬇`），立柱垂直推导用 `add_down_chevron`（`⬇`），研究基础赋能/风险保障用 `add_left_chevron`（`⬅`）；
     - **原图零变形、满框率硬红线（`fill_ratio >= 70%`）与四角残字净边**：`add_figure` 自动锁定原生宽高比，且 `SlideDeck.lint()` 强制拦截填充率 `<70%` 的“大框漂小图 / 窄格塞长条”空洞排版——遇到 4–5 子图横排长条（`ar > 3.0`）必须拆分为上下双排大图匹配框体比例，并用 `strip_corner_sublabel()` 抹除子图左上角残留的半截 `a. / b. / d.` 序号及原图自带小字副标题。
   - 详见：[figure-routing-and-taste.md](./references/figure-routing-and-taste.md)。

---

## 端到端五阶段执行协议（含两道人工确认门禁）

接到新建或重构学术 PPT 任务时，严格按以下 5 个阶段推进，**严禁跳过确认门禁直接闷头生成几十页终稿**：

### Stage 0：素材探测与主题提取（自动化预处理）
1. 阅读 [slide-component-catalog.md](./references/slide-component-catalog.md) 与 [narrative-assembly-guide.md](./references/narrative-assembly-guide.md)。
2. **提取原论文图片与题注**：若用户提供了 PDF 论文，运行 `scripts/extract_paper_assets.py` 导出高清白底提纯图与 `manifest.json`（若需裁剪矢量图或复合大图子面板，阅读 [figure-routing-and-taste.md](./references/figure-routing-and-taste.md) 使用 `--crop` 360 DPI 模式）。
3. **确定视觉主题**：
   - 若用户提供了参考 `.pptx`，运行 `scripts/extract_theme.py` 提取色板、字体与校徽 JSON；
   - 若未提供参考 `.pptx`，默认选用 `themes/nsfc_blue.json`（或按红系院系校色选用 `themes/crimson_red.json`）。

### Stage 1：科学问题校准与逐页配方卡分镜表（🛑 Gate 1 必停确认！）
1. 检查用户给出的科学问题是否混入了“单一应用场景”或“具体工程器械”，必要时给出凝练建议；多论文答辩须明确**主线 + 桥梁 + 支线**关系，并严守**已发表成果绝不排入未来计划**的边界。
2. 输出精炼的**逐页分镜与配方卡映射表**（页码 · 所属组件类 · 选用的配方卡 ID 如 `RQ-01`/`ARCH-01`/`RES-02` · 页标题 · 绑定的原论文图号或拟绘图表 · 核心结论），**相邻页不重复同一配方卡 ID**。
3. **停下请用户确认分镜与主题（Gate 1）**；用户拍板后再进入打样。

### Stage 2：代表性难点页打样锁死（🛑 Gate 2 推荐确认）
1. 针对整套规模较大（$\ge 15$ 页）或首次对齐视觉风格的任务，先从 [build_20_recipe_cards.py](./demos/build_20_recipe_cards.py) 复制对应卡型函数，用用户真实数据与原论文配图生成 **1–2 页代表性难点页**（如 1 页 `ARCH-01 / RQ-01` 逻辑页 + 1 页 `RES-02 / METH-01` 图文实证页）。
2. 运行 `deck.lint()` 与 `scripts/render_slides.py`，通过多模态视觉工具（如 `read_file`）自检无误后发给用户确认字号、留白与箭头引导手感（若用户明确要求“直接出全套”且已确认 `v4` 风格，可合并推进）。

### Stage 3：整套 PPTX 代码生成与三重自愈质检闭环
1. 编写整套构建脚本（导入 `scripts/slide_primitives.py`），逐页填入高密度学术短语，同步将完整口播串讲词写入每页 `slide.notes_text`。
2. **执行三重硬性质检（未全部清零前绝不交付）**：
   - **程序排版静态检查**：调用 `errors, warnings = deck.lint()`，确保 **0 越界、0 元素碰撞、0 文本框溢出、0 孤词折行（“拐弯”）、0 提纲副文与自辩元标签、0 标题折行或撞徽标、0 低填充空框（`<70%`）、0 图片比例漂移**；
   - **OOXML 包结构校验**（将 `<SKILL_DIR>` 替换为本技能所在目录路径）：
     ```bash
     python3 <SKILL_DIR>/scripts/validate_pptx.py /path/to/deck.pptx
     ```
   - **高清渲染与逐页目视审查**：
     ```bash
     python3 <SKILL_DIR>/scripts/render_slides.py /path/to/deck.pptx /path/to/previews --contact-sheet
     ```
     必须通过多模态看图工具（如 `read_file`）查看缩略总览表与关键单页 PNG，对照 [figure-routing-and-taste.md](./references/figure-routing-and-taste.md) 确认：**零灰框/浅色框、零文字遮挡压线、零孤字换行、图片白底无缝融合、流向箭头居中美观**。发现瑕疵立即微调脚本重编。

### Stage 4：同步交付可编辑 `.pptx`、预览图与独立口播讲稿
1. 调用 `deck.export_speaker_script(md_path)` 导出与页码严格对应的逐页口播串讲稿（同时已内嵌于 `.pptx` 的演示者备注 `Speaker Notes` 中）。
2. 若在已有 `.pptx` 上局部迭代修改，严格遵守**改动半径锁死（Scope Lock）**：仅重刷用户点名修改的页面与对应预览图，在确认是否存在本地手动微调前不盲目覆盖周边文档。

---

## 内置脚本与资源目录速查

- `scripts/slide_primitives.py`：零依赖原生 OOXML 布局原语库（`Theme`, `Box`, `Slide`, `SlideDeck`, `lint()`, `export_speaker_script()`, `render_pptx_previews()`）
- `scripts/extract_paper_assets.py`：PDF 论文内嵌图提取、360 DPI 矢量区域裁剪（`--crop`）、题注关联与 `#FFFFFF` 近白底色提纯
- `scripts/extract_theme.py`：从用户参考 `.pptx` 自动提取主题色板、字体与母版 Logo
- `scripts/validate_pptx.py`：OOXML / OPC 关系完整性、尺寸与重复 ID 校验器
- `scripts/render_slides.py`：跨平台 LibreOffice / Headless Chrome + PyMuPDF / Poppler 高清渲染器（支持 SVG 流向箭头、组变换与 `--contact-sheet` 总览图）
- `demos/build_20_recipe_cards.py`：8 大类 × 20 张 `v4` 配方卡完整可运行标准源码库（支持一键自动合成示例配图）
- `themes/nsfc_blue.json` / `themes/crimson_red.json`：内置双标杆学术主题令牌
