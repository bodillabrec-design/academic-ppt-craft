<div align="center">

# 🎓 Academic-PPT-Craft (`v4`)

**拒绝廉价“前端灰框 AI 味”——专为学术答辩、顶会 Oral 与基金汇报打造的确定性原生 OOXML PPT 引擎**

[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](./LICENSE)
[![Python 3.9+](https://img.shields.io/badge/Python-3.9%2B-3776AB.svg)](https://www.python.org/)
[![OOXML Native](https://img.shields.io/badge/OOXML-100%25%20Native%20Editable-02549D.svg)](./examples/20_recipe_cards_v4.pptx)
[![Agent Skill](https://img.shields.io/badge/Agent%20Skill-Claude%20Code%20%7C%20Cursor%20%7C%20Codex%20%7C%20Antigravity%20%7C%20ChatGPT-C00000.svg)](./SKILL.md)

**[简体中文](./README.md) · [English](./README_EN.md) · [下载 20 页原生可编辑样片 (.pptx)](./examples/20_recipe_cards_v4.pptx)**

</div>

---

## 为什么做这个项目？

用通用大模型或市面 AI PPT 工具做学术汇报时，几乎都会撞上导师和评审专家最反感的四大顽疾：
1. **满屏廉价“前端网页灰框味”**：灰底套浅灰卡片、Emoji 贴纸徽章、CSS 左竖色条、`11pt` 蚂蚁字密密麻麻；
2. **不懂学术答辩逻辑**：把“应用场景”或“某台工程设备”错当成**关键科学问题**，把“已发表论文”重复塞进“未来研究计划”，满口“痛点、抓手、赋能、生态闭环”；
3. **瞎画假图、拉变形真图**：不用原论文真实实验曲线与装置图，或者把长条序列图硬塞进方框拉扁变形；
4. **排版细节粗糙**：单行结论句末掉出 `>93%`、`('24)` 一两个孤字“拐弯”，标题撞上右上角校徽。

**Academic-PPT-Craft** 不靠玄学提示词撞运气，而是把**“8 大类 × 20 张学术答辩版式配方卡”**与**“零外部 PPT 库依赖的原生 OOXML 排版及 `lint()` 自动质检引擎”**直接固化为代码级 Agent Skill。

![Before vs After](./assets/before_vs_after.png)

---

## 8 大类 × 20 张学术版式配方卡全景

每一张配方卡均通过 `SlideDeck.lint()`（**0 越界 · 0 元素碰撞 · 0 孤词折行 · 0.00% 图片拉伸变形**）与 Microsoft PowerPoint OOXML 结构校验，所有文字、圆角框、学术三线表、流向箭头均为 **100% 原生可编辑矢量对象**（直接下载 [`examples/20_recipe_cards_v4.pptx`](./examples/20_recipe_cards_v4.pptx) 即可在 PowerPoint / Keynote 中点击编辑）：

![20 Recipe Cards Overview](./assets/20_recipe_cards_overview.png)

---

## 核心特性对比

| 维度 | 普通 AI PPT / `python-pptx` 自由生成 | Academic-PPT-Craft (`v4` 原生引擎) |
| :--- | :--- | :--- |
| **学术叙事骨架** | 机械切分“左三点、右三点” | **科学问题三层校准**（剥离场景与器械）+ 单篇 Oral / 多论文答辩双模编排 |
| **视觉图底规范** | 浅灰 `#F1F5F9` 死框 + 渐变药丸 + Emoji | **100% `#FFFFFF` 纯白零灰框** + `1.0pt` 黑细框 + 跨框主色胶囊 / 纯白破框标题 |
| **答辩字号与流向** | `11–14pt` 塞满长句，模块孤立悬浮 | **`32pt` 标题 / `18–22pt` 正文与三线表** + 显式逻辑连接件（`➔` `➕` `⬇` `⬅`） |
| **原论文图表处理** | 忽略原图或任意拉伸变形、带灰扫描底 | PDF **360 DPI 矢量无损局部裁切** + 近白底色自动提纯 `#FFFFFF` + 抹除角落残余 `a./b.` 序号 |
| **排版自动捉虫** | 肉眼抽盲盒，常有文字溢出与句末孤字 | 内置 **`SlideDeck.lint()` 静态几何检查器**：自动拦截溢出、碰撞、`<70%` 空框与句末孤词“拐弯” |
| **模板与讲稿交付** | 破坏学校官方封面，无配套口播词 | 支持**原样克隆既有封面/致谢页及吸取校色院徽**，一键同步导出内嵌 `Speaker Notes` 与独立口播稿 |

---

## 一键安装（支持全平台 AI Agent 与网页版 ChatGPT）

### 1. Claude Code / Cursor / Codex / Antigravity（推荐）

直接将仓库克隆到对应 Agent 的 `skills` 目录即可自动识别激活：

```bash
# Claude Code (全局技能)
git clone https://github.com/bodillabrec-design/academic-ppt-craft.git ~/.claude/skills/academic-ppt-craft

# Cursor (项目级或全局技能)
git clone https://github.com/bodillabrec-design/academic-ppt-craft.git .cursor/skills/academic-ppt-craft

# OpenAI Codex CLI
git clone https://github.com/bodillabrec-design/academic-ppt-craft.git ~/.codex/skills/academic-ppt-craft

# Antigravity / Gemini CLI
git clone https://github.com/bodillabrec-design/academic-ppt-craft.git ~/.gemini/config/skills/academic-ppt-craft
```

安装轻量 Python 图像处理依赖（核心 `.pptx` 生成引擎本身**无需安装 `python-pptx`**）：

```bash
pip install -r requirements.txt
```
> 可选：如需在无 Chrome 环境下将 `.pptx` 渲染为高清预览 PNG，可安装 LibreOffice（`brew install --cask libreoffice` 或 `apt install libreoffice poppler-utils`）。

### 2. 网页版 ChatGPT（Code Interpreter 沙箱直接使用）

无需本地配环境！将本仓库打包为 `.zip`，与你的**论文 PDF（+ 可选学校模板 `.pptx`）**一起拖进网页版 ChatGPT 对话框，发送以下提示词：

> 我上传了 `academic-ppt-craft` 技能包和论文 PDF。请先解压技能包，完整阅读 `SKILL.md`、`references/` 下的 3 份规范及 `demos/build_20_recipe_cards.py`。
> 严格遵守五阶段协议（严禁使用 `python-pptx`，必须 `import slide_primitives` 并确保 `deck.lint()` 为 `0 errors, 0 warnings`）：请先解构论文并输出 **Stage 1 逐页配方卡分镜表**，停下等我确认后再生成 PPTX 与逐页口播稿。

---

## 快速体验与使用示例

### 本地 3 秒运行 20 张标准配方卡 Demo

无需准备任何外部图片（脚本会自动调用 `matplotlib` 合成 300 DPI 封闭坐标轴科研示例图并完成排版校验）：

```bash
python3 demos/build_20_recipe_cards.py --out-pptx examples/20_recipe_cards_v4.pptx
python3 scripts/validate_pptx.py examples/20_recipe_cards_v4.pptx
```

切换为学院暗砖红主题（`crimson_red`）：

```bash
python3 demos/build_20_recipe_cards.py \
  --theme themes/crimson_red.json \
  --out-pptx examples/20_recipe_cards_crimson.pptx
```

### 在 Agent 中触发技能的典型指令

- **单篇论文组会 / 顶会 Oral 汇报（推荐 13–16 页）**：
  > “读取 `paper.pdf`，用 `academic-ppt-craft` 帮我做一套 15 页的顶会 Oral 汇报 PPT（英文标题中文要点，默认国自然蓝主题），先给我看分镜表。”
- **多论文硕博开题 / 中期 / 毕业 / 基金答辩（推荐 22–30 页）**：
  > “这里是我已发表的 2 篇论文 PDF、开题报告初稿 `proposal.docx` 和学院模板 `template.pptx`。请按 `academic-ppt-craft` 帮我梳理核心科学问题，保留原模板封面封底与校徽，做出答辩 PPT 和每页 45 秒口播串讲稿。”

---

## 20 张学术配方卡速查表

| 类别 | 配方卡 ID | 版式骨架与视觉流向 | 典型适用场景 |
| :--- | :--- | :--- | :--- |
| **1. 研究背景 (`BG`)** | `BG-01` | 4 列技术代际演进框（`➔` 串联，末列主色高亮）+ 底栏 | 从临床/工程需求引出 3 代传统局限并落到本文新范式 |
| | `BG-02` | 左作用界面机理大图 `➔` 右三重受限失真挑战子槽 | 拆解复杂跨层/动态耦合环境下的物理矛盾 |
| **2. 综述与空白 (`RW`)** | `RW-01` | 全宽代表作学术三线表 `⬇` 研究空白收束黑框 | 多维定量横评国内外主流路线，严密导出领域空白 |
| | `RW-02` | 左精简能力对比三线表 `➔` 右二维研究定位散点象限 | 凸显本文在两个正交核心维度开拓右上角新象限 |
| **3. 科学问题 (`RQ`)** | `RQ-01` | 三立柱（失控现象 + 机理图 `⬇` 红字关键科学问题 1/2/3） | 开题/基金答辩最经典的“现象→机理→科学问题”垂直推导 |
| | `RQ-02` | 双层总目标头 + 左三问内涵拆解 `➔` 右无描边三圆交叉图 | 交代课题总目标、三问理论内涵与多学科交叉属性 |
| | `RQ-03` | 左“传统技术” `➔` 中“关键问题” `➔` 右“拟实现突破” | 极高张力的纯逻辑三栏双燕尾桥接对比页 |
| **4. 目标与架构 (`ARCH`)** | `ARCH-01` | 左总课题脊柱 ── 问题(1–3) ── 拟开展内容 `◄` 已开展基础 | **多论文综合答辩必选总纲页**：一图讲透前期论文如何支撑新课题 |
| | `ARCH-02` | 顶部核心策略与优势总纲 `⬇` 下方四大技术支柱 `➡` 串联 | 单篇论文或系统型课题的软硬件闭环总体架构 |
| **5. 研究设计 (`METH`)** | `METH-01` | [左结构/硬件框 `➕` 右感知/算法框] `⬇` 仿真结果与无框方程 | 展示“硬件/结构 + 核心算法”协同导出控制方程与关键指标 |
| | `METH-02` | 左上传统局限 `⬇` 左下本文新机制 `➔` 右仿真大图 + 三联 KPI | 聚焦单一核心算法创新（如新网络/新求解器对比传统迭代） |
| | `METH-03` | 三步因果递进框（`➔` 串联）+ 底部解耦/等剂量对照组设计横幅 | 开题/中期“研究方案与可行性”章节的时序实验设计 |
| **6. 成果实证 (`RES`)** | `RES-01` | 顶部问题与思路 + 左自研真机实验台大图 `➔` 右性能超越三线表 | 展示自研硬件样机/测试平台并与商用及文献指标硬核对比 |
| | `RES-02` | 左上下双排宽幅时间序列帧对照 `➔` 右误差演化曲线 + 结论 | 适配宽高比 `>2.2:1` 的高速相机/显微镜序列帧与动态跟踪曲线 |
| | `RES-03` | [左上场表征图 `⬇` 左下 4 条定量结论] `➔` 右 `2×2` 消融曲线矩阵 | 承载原论文多子图定量评估与模块消融曲线，绝不压扁图表 |
| | `RES-04` | 左多工况/活体等剂量对照拼版 `➔` 右统计检验表（含 $N, p$ 值与边界） | 严谨交代样本量、显著性检验及当前实验未覆盖边界 |
| **7. 总结创新 (`SUM`)** | `SUM-01` | 三立柱（挑战 `⬇` 发明/揭示了核心突破蓝条 + 代表作）`⬇` 验证场景 | 毕业/人才答辩高潮总结页，挑战—原创突破—代表作一一挂钩 |
| | `SUM-02` | 三行水平回扣流（左主色框点名科学问题 `➔` 右方法创新与定量指标） | 逐条回扣前文提出的科学问题，形成严密首尾闭环 |
| **8. 后续计划 (`PLAN`)** | `PLAN-01` | 顶部时间轴长箭头（4 节点 `⬇`）+ 4 阶段里程碑与定量转段判据 | 开题/中期时间规划（严守红线：绝不混入已发表工作） |
| | `PLAN-02` | 左三维可考核预期成果（理论/原型/论文专利）`◄` 右技术风险与 Plan B | 基金/开题收尾保障页，主动亮出潜在工程风险与备选方案 |

---

## 仓库目录结构

```text
academic-ppt-craft/
├── SKILL.md                          # Agent Skill 核心协议（五阶段执行流与两道人工确认门禁）
├── references/
│   ├── slide-component-catalog.md    # 8 大类 × 20 张配方卡选型表、原图比例路由与字数红线
│   ├── narrative-assembly-guide.md   # 科学问题三层校准、单篇/多篇标准卡组与逐页口播稿规范
│   └── figure-routing-and-taste.md   # PDF 360 DPI 矢量裁剪、白底提纯与“去 AI 味”六条禁令
├── scripts/
│   ├── slide_primitives.py           # 零外部 PPT 库依赖的原生 OOXML 排版原语 + lint() 静态质检器
│   ├── extract_paper_assets.py       # PDF 论文原图提取、矢量区域裁剪、角落残字抹除与白底提纯
│   ├── extract_theme.py              # 从参考 .pptx 自动提取校色、字体层级与母版校徽
│   ├── validate_pptx.py              # Microsoft PowerPoint OOXML / OPC 包关系完整性校验器
│   └── render_slides.py              # 跨平台 LibreOffice / Headless Chrome 高清 PNG 与总览图渲染器
├── themes/
│   ├── nsfc_blue.json                # 经典国自然/学位答辩深蓝正红主题 (#02549D + #C00000)
│   └── crimson_red.json              # 高校院系暗砖红主题 (#A5300F + #02549D)
├── demos/
│   ├── build_20_recipe_cards.py      # 全部 20 张配方卡完整可运行标准源码
│   └── generate_demo_figures.py      # 自动合成 300 DPI 封闭坐标轴科研示例配图
└── examples/
    └── 20_recipe_cards_v4.pptx       # 开箱可下载体验的 20 页原生可编辑样片
```

---

## License

本项目基于 [MIT License](./LICENSE) 开源，欢迎自由用于个人学术汇报、课题组模板定制与二次开发。如果这个项目帮你在组会、答辩或基金汇报中省下了熬夜调格式的时间，欢迎点亮一颗 **Star ⭐**！
