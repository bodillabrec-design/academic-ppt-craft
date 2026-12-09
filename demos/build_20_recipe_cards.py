#!/usr/bin/env python3
"""
build_20_recipe_cards.py — Verified Reference Implementation of All 20 Academic PPT Recipe Cards (v4 Standard).

Copy and adapt individual card builders (`BG-01` .. `PLAN-02`) when assembling a user's presentation!
Every card enforces:
  1. 32pt bold primary slide titles, 18.5–22pt capsules/banners, 16.5–20.5pt body & academic three-line tables
  2. Strictly ZERO gray boxes / ZERO pastel fills: 100% #FFFFFF canvas & interiors + #000000 1.0pt rounded frames
  3. Explicit module-to-module visual guidance connectors:
     - `add_notched_arrow` (➔), `add_plus_sign` (➕) + `add_down_chevron` (⬇), `add_left_chevron` (⬅)
"""
import argparse
import os
import sys
import tempfile

SKILL_ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
sys.path.insert(0, os.path.join(SKILL_ROOT, "scripts"))
sys.path.insert(0, os.path.dirname(__file__))

from slide_primitives import Box, SlideDeck, Theme, render_pptx_previews
from generate_demo_figures import ensure_demo_figures


def build_all_20_v4(fig_fn, theme: Theme) -> SlideDeck:
    deck = SlideDeck(theme=theme)
    pri = theme.primary
    acc = theme.accent

    # =========================================================================
    # 01. BG-01: 研究背景与技术演进 (4 progression frames chained by notched arrows ➔ + bottom banner)
    # =========================================================================
    s = deck.new_slide()
    s.mount_ls_header("研究背景与应用价值", page_label="1")
    cb = Box(0.48, 1.10, 12.37, 5.78)
    top_b, rest = cb.cut_top(0.52, gap=0.14)
    mid_b, bot_ban = rest.cut_bottom(0.50, gap=0.16)

    s.add_lead_box(top_b, "深部微血管管径 **< 1.5 mm** 且伴随高速脉动流，现有介入操控面临**穿透深度与自由度**双重制约：", font_pt=20.0)
    cols = mid_b.split_h([1, 1, 1, 1.05], gap=0.38)
    bg01_specs = [
        ("机械导丝介入", "bg_mod_1.png", False, ["接触式刚性推进", "!!分叉摩擦易穿孔!!"]),
        ("外源磁场驱动", "bg_mod_2.png", False, ["体外大线圈梯度", "!!场强呈 r^-4^ 衰减!!"]),
        ("传统聚焦超声", "bg_mod_3.png", False, ["单一静态球面焦斑", "!!脉动流极易脱锁!!"]),
        ("全息超声操控", "bg_mod_4.png", True, ["千通道波前逆求解", "@@深穿透 + 动态多阱@@"]),
    ]
    for idx, (b_title, f_img, is_ours, lines) in enumerate(bg01_specs):
        if is_ours:
            inn = s.add_ls_blue_frame(cols[idx], b_title, badge_pt=19.5, border_color=acc, border_pt=1.5, pad_inner=(0.10, 0.10, 0.10, 0.10))
        else:
            inn = s.add_ls_knockout_frame(cols[idx], b_title, title_color="000000", title_pt=19.5, pad_inner=(0.10, 0.10, 0.10, 0.10))
        fb, tb = inn.split_v([0.58, 0.42], gap=0.06)
        s.add_figure(fb, fig_fn(f_img), label=f"bg01_f_{idx}")
        s.add_shape(tb, paragraphs=lines, font_pt=17.5, color="000000", bold=is_ours, align="c", valign="ctr",
                    line_spacing=1.28, pad=(0, 0, 0, 0), label=f"bg01_t_{idx}")
        if idx < 3:
            s.add_notched_arrow(cols[idx].right + 0.04, mid_b.cy + 0.10, w=0.30, h=0.28, color=acc if idx == 2 else pri)
    s.add_takeaway_banner(bot_ban, "非侵入式动态全息声场操控是突破深部微尺度介入瓶颈的理想物理途径", solid=True)

    # =========================================================================
    # 02. BG-02: 核心对象物理机理拆解 ([Left Mechanism Frame] ➔ [Right 3 Layered Bottlenecks] -> Bottom Banner)
    # =========================================================================
    s = deck.new_slide()
    s.mount_ls_header("跨界面超声传递与流固作用机理", page_label="2")
    cb = Box(0.48, 1.12, 12.37, 5.76)
    mid_b, bot_ban = cb.cut_bottom(0.50, gap=0.16)
    left_b, right_b = mid_b.split_h([0.50, 0.50], gap=0.58)

    in_l = s.add_ls_blue_frame(left_b, "异质组织—脉动血管作用界面", badge_pt=19.5)
    s.add_figure(in_l, fig_fn("bg_interface_mech.png"), label="bg02_mech")
    s.add_notched_arrow(left_b.right + 0.08, mid_b.cy + 0.10, w=0.42, h=0.36, color=pri)

    in_r = s.add_ls_blue_frame(right_b, "体内受限环境三重失真挑战", badge_pt=19.5, pad_inner=(0.16, 0.12, 0.16, 0.12))
    r_slots = in_r.split_v([1, 1, 1], gap=0.14)
    bg02_items = [
        ("@@1. 声学传递失真@@：肌骨声速跳变", "透射波前相差 !!Δφ > 0.6π!!，声阱梯度衰减 >45%"),
        ("@@2. 界面流体冲刷@@：心搏剪切流场", "峰值流速达 !!20 cm/s!!，恒压声阱难以抗冲刷驻留"),
        ("@@3. 观测反馈盲区@@：收发同频互扰", "外部超声帧周期 **>35 ms**，驱动强波束淹没回波"),
    ]
    for i, (h_line, d_line) in enumerate(bg02_items):
        s.add_shape(r_slots[i], prst="roundRect", adj_val=6000, fill="FFFFFF", border="000000", border_pt=0.85,
                    paragraphs=[h_line, d_line], font_pt=17.5, color="000000", align="l", valign="ctr",
                    line_spacing=1.26, pad=(0.14, 0.06, 0.12, 0.06), label=f"bg02_r_{i}")
    s.add_takeaway_banner(bot_ban, "亟需由“均质静态水箱开环操控”转向“跨异质层与脉动流实时闭环声操控”", solid=True)

    # =========================================================================
    # 03. RW-01: 多维代表作学术三线表 + 向下导出研究空白 (Table ⬇ Gap Frame)
    # =========================================================================
    s = deck.new_slide()
    s.mount_ls_header("国内外研究现状与共性瓶颈", page_label="3")
    cb = Box(0.48, 1.10, 12.37, 5.78)
    top_b, rest = cb.cut_top(0.48, gap=0.12)
    tbl_b, gap_box = rest.cut_bottom(0.92, gap=0.40)

    s.add_lead_box(top_b, "现有微尺度非接触操控主要沿**静态声全息、外源磁控伺服、开环相控声镊**三条路线演进：", font_pt=20.0)
    s.add_three_line_table(
        tbl_b,
        ["代表性路线", "声场自由度", "相差自校准", "流场闭环", "核心局限"],
        [
            ["静态声全息 (*Nature* '16)", "静态高分辨", "✗ 固定无补偿", "✗ 开环", "成型后无法动态重构"],
            ["电磁微纳伺服 (*T-RO* '22)", "全局单梯度", "✓ 磁场无畸变", "✓ 体外视觉", "深部梯度急剧衰减"],
            ["球面聚焦超声 (*FUS* '21)", "单焦点扫描", "△ 离线配准", "✗ 机械滞后", "无多阱与涡旋零压核"],
            ["开环相控声镊 (*APL* '25)", "动态 300 Hz", "✗ 均质水假设", "✗ 无反馈", "跨组织焦斑严重发散"],
            ["本课题：同孔径闭环全息", "!!1 kHz 多涡旋!!", "!!✓ 回波逆补偿!!", "!!✓ 流场 MPC!!", "!!深穿透 + 微米级锁定!!"],
        ],
        col_weights=[1.35, 0.92, 0.98, 0.92, 1.25], highlight_rows=[4], font_pt=16.2, header_pt=17.5,
        align_cols=["l", "c", "c", "c", "l"], label="rw01_tbl"
    )
    s.add_down_chevron(cb.cx, tbl_b.bottom + 0.04, w=0.48, h=0.30, color=pri)
    s.add_shape(
        gap_box, prst="roundRect", adj_val=6000, fill="FFFFFF", border="000000", border_pt=1.2,
        paragraphs=[
            "!!领域共性空白!!：高自由度动态声全息仍停留在**均质静态开环演示**，尚缺面向异质相差与脉动流的**同孔径感知—控制闭环体系**。"
        ],
        font_pt=18.5, color="000000", align="c", valign="ctr", pad=(0.18, 0.08, 0.18, 0.08), label="rw01_gap"
    )

    # =========================================================================
    # 04. RW-02: 左对比表 ➔ 右二维研究定位象限 (Left Table Frame ➔ Right Quadrant Frame)
    # =========================================================================
    s = deck.new_slide()
    s.mount_ls_header("研究定位：填补高维动态闭环声操控空白", page_label="4")
    cb = Box(0.48, 1.12, 12.37, 5.76)
    mid_b, bot_ban = cb.cut_bottom(0.50, gap=0.16)
    left_b, right_b = mid_b.split_h([0.50, 0.50], gap=0.56)

    in_l = s.add_ls_knockout_frame(left_b, "代表工作能力横评", title_color="000000", title_pt=20.0, pad_inner=(0.12, 0.12, 0.12, 0.10))
    s.add_three_line_table(
        in_l,
        ["代表路线", "动态场", "相差校准", "闭环"],
        [
            ["静态声全息 ('16)", "✗", "✗", "✗"],
            ["磁控伺服 ('22)", "△", "—", "✓"],
            ["开环相控 ('25)", "✓", "✗", "✗"],
            ["单焦多普勒 ('24)", "✗", "△", "△"],
            ["本课题 (Ours)", "!!✓ 1kHz!!", "!!✓ PINN!!", "!!✓ MPC!!"],
        ],
        col_weights=[1.45, 0.78, 0.85, 0.85], highlight_rows=[4], font_pt=16.5, header_pt=17.2, label="rw02_tbl"
    )
    s.add_notched_arrow(left_b.right + 0.07, mid_b.cy + 0.08, w=0.42, h=0.36, color=acc)

    in_r = s.add_ls_blue_frame(right_b, "可编程维度 × 复杂介质鲁棒性", badge_pt=19.5, pad_inner=(0.12, 0.08, 0.12, 0.08))
    s.add_figure(in_r, fig_fn("rw_quadrant.png"), label="rw02_quad")
    s.add_takeaway_banner(bot_ban, "耦合亚毫秒逆全息与同孔径状态估计，开拓右上角“高维全息 × 实时闭环”新象限", solid=True)

    # =========================================================================
    # 05. RQ-01: 三立柱“挑战 ↓ 关键科学问题”垂直推导
    # =========================================================================
    s = deck.new_slide()
    s.mount_ls_header("基础性挑战与关键科学问题", page_label="5")
    cb = Box(0.48, 1.18, 12.37, 5.66)
    pillars = cb.split_h([1, 1, 1], gap=0.30)
    p12_data = [
        ("挑战1：介质散射失焦", "多层组织声速跳变致焦斑分裂", "rq_ch1.png", "问题1：跨层相差逆求解难题"),
        ("挑战2：脉动流固失稳", "高速剪切流冲击致声阱脱锁", "rq_ch2.png", "问题2：非定常流驻留难题"),
        ("挑战3：收发孔径互扰", "驱动波淹没回波且反馈滞后", "rq_ch3.png", "问题3：同孔径闭环控制难题"),
    ]
    for idx, (b_title, desc, f_img, q_out) in enumerate(p12_data):
        pin = s.add_ls_blue_frame(pillars[idx], b_title, badge_pt=20.0, pad_inner=(0.14, 0.14, 0.14, 0.14))
        desc_b, rest = pin.cut_top(0.48, gap=0.08)
        fig_b, q_b = rest.cut_bottom(0.56, gap=0.48)
        s.add_shape(desc_b, paragraphs=[desc], font_pt=19.0, color="000000", align="c", valign="ctr", pad=(0, 0, 0, 0), label=f"rq01_d_{idx}")
        s.add_figure(fig_b, fig_fn(f_img), label=f"rq01_f_{idx}")
        s.add_down_chevron(pillars[idx].cx, fig_b.bottom + 0.08, w=0.48, h=0.34, color=pri)
        s.add_shape(q_b, paragraphs=[f"!!{q_out}!!"], font_pt=20.0, align="c", valign="ctr", pad=(0, 0, 0, 0), label=f"rq01_q_{idx}")

    # =========================================================================
    # 06. RQ-02: 总目标横幅 + 左三问拆解 ➔ 右三学科交叉韦恩图
    # =========================================================================
    s = deck.new_slide()
    s.mount_ls_header("研究目标与关键科学问题", page_label="6")
    cb = Box(0.48, 1.12, 12.37, 5.76)

    hdr_top, rest0 = cb.cut_top(0.46, gap=0.0)
    goal_sub, rest = rest0.cut_top(0.76, gap=0.22)
    s.add_shape(hdr_top, prst="roundRect", adj_val=10000, fill=pri,
                paragraphs=["深部受限血管全息超声闭环操控体系"], font_pt=20.5, color="FFFFFF", bold=True, align="c", valign="ctr", label="rq02_h1")
    s.add_shape(goal_sub, prst="roundRect", adj_val=6000, fill="FFFFFF", border=pri, border_pt=1.2,
                paragraphs=["!!研究目标!!：@@建立跨异质组织实时相差自校准全息理论与同孔径闭环控制方法，实现 ≥50 mm 深部脉动流下微目标 <15 μm 无创鲁棒操控。@@"],
                font_pt=18.5, align="l", valign="ctr", line_spacing=1.25, pad=(0.18, 0.06, 0.18, 0.06), label="rq02_h2")

    left_b, right_b = rest.split_h([0.56, 0.44], gap=0.48)
    q_rows = left_b.split_v([1, 1, 1], gap=0.14)
    rq02_qs = [
        ("**关键科学问题一**：!!跨异质层声波前逆散射!!", "▪ 多层声速跳变下三维势阱畸变规律与亚毫秒收敛边界"),
        ("**关键科学问题二**：!!非定常脉动流固声动态耦合!!", "▪ 搏动流边界层内双声涡旋驻留标度律与热安全包络"),
        ("**关键科学问题三**：!!同孔径受限观测闭环可控性!!", "▪ 交织脉冲多普勒联合估计误差下界与滚动 MPC 稳定域"),
    ]
    for i, (qt, qd) in enumerate(rq02_qs):
        s.add_shape(q_rows[i], paragraphs=[qt, qd], font_pt=18.5, color="000000", line_spacing=1.30,
                    space_after_pt=4.0, valign="ctr", pad=(0, 0, 0, 0), label=f"rq02_q_{i}")

    s.add_notched_arrow(left_b.right + 0.04, rest.cy, w=0.38, h=0.34, color=pri)
    s.add_figure(right_b, fig_fn("venn_soft.png"), caption="声学成场 — 界面力学 — 闭环控制三元交叉", caption_pt=16.0, label="rq02_venn")

    # =========================================================================
    # 07. RQ-03: 传统技术 ➔ 关键问题 ➔ 拟实现突破 三栏燕尾桥接
    # =========================================================================
    s = deck.new_slide()
    s.mount_ls_header("关键问题与范式跨越", page_label="7")
    cb = Box(0.55, 1.12, 12.23, 5.76)
    top_b, rest = cb.cut_top(0.54, gap=0.18)
    mid_b, bot_b = rest.cut_bottom(0.54, gap=0.20)

    s.add_shape(top_b, paragraphs=["@@传统技术@@：局限于均质水介质简单聚焦，脉动流（> 5 cm/s）下微粒极易冲刷脱锁。"],
                font_pt=20.5, color=pri, valign="ctr", pad=(0, 0, 0, 0), label="rq03_top")

    c_left, c_mid, c_right = mid_b.split_h([0.88, 1.24, 0.92], gap=0.62)
    in_l = s.add_ls_knockout_frame(c_left, "传统技术", title_color="000000", title_pt=22.0)
    s.add_shape(Box(c_mid.x, c_mid.y, c_mid.w, 0.42), paragraphs=["**关键问题**"], font_pt=22.0,
                color="000000", align="c", valign="ctr", pad=(0, 0, 0, 0), label="rq03_mhdr")
    in_m = Box(c_mid.x, in_l.y, c_mid.w, in_l.h)
    in_r = s.add_ls_knockout_frame(c_right, "拟实现突破", title_color="000000", title_pt=22.0)

    rl, rm, rr = in_l.split_v([1, 1, 1], gap=0.16), in_m.split_v([1, 1, 1], gap=0.16), in_r.split_v([1, 1, 1], gap=0.16)
    rows_11 = [
        ("均质声速假设", "**问题1**：跨异质层相差逆求解难题", "!!回波自标定 (>26 dB)!!"),
        ("单一静态焦斑", "**问题2**：脉动流声阱抗冲刷驻留难题", "!!双涡旋前馈 (≥20 cm/s)!!"),
        ("收发同频互扰", "**问题3**：同孔径时延闭环控制难题", "!!交织多普勒 (<15 μm)!!"),
    ]
    for i, (tl, tm, tr) in enumerate(rows_11):
        s.add_shape(rl[i], paragraphs=[f"@@{tl}@@"], font_pt=20.5, align="c", valign="ctr", pad=(0, 0, 0, 0), label=f"rq03_l_{i}")
        s.add_shape(rm[i], paragraphs=[tm], font_pt=20.5, color="000000", align="c", valign="ctr", pad=(0, 0, 0, 0), label=f"rq03_m_{i}")
        s.add_shape(rr[i], paragraphs=[tr], font_pt=20.0, align="c", valign="ctr", pad=(0, 0, 0, 0), label=f"rq03_r_{i}")
        s.add_notched_arrow(c_left.right + 0.09, rm[i].cy, w=0.44, h=0.34, color=pri)
        s.add_notched_arrow(c_mid.right + 0.09, rm[i].cy, w=0.44, h=0.34, color=acc)

    s.add_shape(bot_b, paragraphs=["@@拟开展工作@@：采用相差自校准动态全息声场，实现深部脉动流环境下微尺度目标闭环操控。"],
                font_pt=20.5, color=pri, valign="ctr", pad=(0, 0, 0, 0), label="rq03_bot")

    # =========================================================================
    # 08. ARCH-01: 总课题 → 关键问题 → 拟开展工作 ◄══ 已开展工作
    # =========================================================================
    s = deck.new_slide()
    s.mount_ls_header("拟开展的研究内容与研究基础", page_label="8")
    cb = Box(0.48, 1.16, 12.37, 5.70)
    spine_b, rest = cb.cut_left(0.76, gap=0.34)
    s.add_shape(spine_b, prst="roundRect", adj_val=10000, fill=pri,
                paragraphs=["深", "部", "脉", "动", "流", "全", "息", "声", "闭", "环", "操", "控"],
                font_pt=19.5, color="FFFFFF", bold=True, align="c", valign="ctr",
                line_spacing=1.06, space_after_pt=0.5, pad=(0.04, 0.06, 0.04, 0.06), label="arch01_spine")

    col_q, col_main, col_base = rest.split_h([0.72, 1.22, 1.16], gap=0.44)
    in_main = s.add_ls_blue_frame(col_main, "拟开展工作", badge_pt=21.0, border_pt=1.5, pad_inner=(0.16, 0.16, 0.16, 0.16))
    in_base = s.add_ls_blue_frame(col_base, "已开展工作 (研究基础)", badge_pt=20.0, border_pt=1.5, pad_inner=(0.16, 0.16, 0.16, 0.16))

    q_rows = Box(col_q.x, in_main.y, col_q.w, in_main.h).split_v([1, 1, 1], gap=0.22)
    m_rows = in_main.split_v([1, 1, 1], gap=0.22)
    b_rows = in_base.split_v([1, 1, 1], gap=0.22)
    p25_items = [
        ("关键问题(1)", "**相差逆解**", "研究内容(1)", "!!回波自标定 PINN 逆全息!!", "硬件基础", "高密相控全息平台 ('24)"),
        ("关键问题(2)", "**脉动驻留**", "研究内容(2)", "!!流场前馈双涡旋势阱合成!!", "机理基础", "双涡旋边界驻留律 ('25)"),
        ("关键问题(3)", "**收发闭环**", "研究内容(3)", "!!同孔径交织多普勒 MPC!!", "控制基础", "同孔径实时伺服 ('25)"),
    ]
    for i, (qlbl, qtxt, mlbl, mtxt, blbl, btxt) in enumerate(p25_items):
        q_top, q_box = q_rows[i].cut_top(0.36, gap=0.03)
        s.add_shape(q_top, paragraphs=[qlbl], font_pt=17.5, color="000000", align="c", valign="b", pad=(0, 0, 0, 0), label=f"a1_ql_{i}")
        s.add_shape(q_box, prst="roundRect", adj_val=8000, fill="FFFFFF", border="000000", border_pt=1.0,
                    paragraphs=[qtxt], font_pt=20.5, color="000000", align="c", valign="ctr", label=f"a1_qb_{i}")

        m_top, m_box = m_rows[i].cut_top(0.36, gap=0.03)
        s.add_shape(m_top, paragraphs=[mlbl], font_pt=17.5, color="000000", align="c", valign="b", pad=(0, 0, 0, 0), label=f"a1_ml_{i}")
        s.add_shape(m_box, prst="roundRect", adj_val=8000, fill="FFFFFF", border="000000", border_pt=1.0,
                    paragraphs=[mtxt], font_pt=19.0, align="c", valign="ctr", label=f"a1_mb_{i}")

        b_top, b_box = b_rows[i].cut_top(0.36, gap=0.03)
        s.add_shape(b_top, paragraphs=[f"@@{blbl}@@"], font_pt=17.5, align="l", valign="b", pad=(0.04, 0, 0, 0), label=f"a1_bl_{i}")
        s.add_shape(b_box, prst="roundRect", adj_val=8000, fill="FFFFFF", border="000000", border_pt=1.0,
                    paragraphs=[btxt], font_pt=17.5, color="000000", align="c", valign="ctr", label=f"a1_bb_{i}")

        s.add_line(spine_b.right, q_box.cy, q_box.x, q_box.cy, color="000000", width_pt=1.5)
        s.add_line(q_box.right, q_box.cy, col_main.x, q_box.cy, color="000000", width_pt=1.5)
        s.add_left_chevron(col_main.right + 0.04, m_box.cy, w=0.36, h=0.34, color=pri)

    # =========================================================================
    # 09. ARCH-02: 核心策略总纲 ⬇ 四大技术支柱串联 (Top Strategy ⬇ 4 Linked Pillars)
    # =========================================================================
    s = deck.new_slide()
    s.mount_ls_header("总体技术方案与核心优势", page_label="9")
    cb = Box(0.48, 1.10, 12.37, 5.78)
    strat_b, rest = cb.cut_top(1.08, gap=0.40)
    s.add_shape(
        strat_b, prst="roundRect", adj_val=5000, fill="FFFFFF", border=pri, border_pt=1.4,
        paragraphs=[
            "@@核心策略@@：基于二维高密压电阵，以**同孔径交织回波**在线辨识相差与流速，实时重构三维涡旋声场。",
            "!!核心优势!!：非侵入深穿透（≥50 mm）、亚毫秒重编程（0.65 ms）、热与声压双闭锁（<41.5 °C）。",
        ],
        font_pt=18.0, color="000000", line_spacing=1.26, space_after_pt=4.0, valign="ctr", pad=(0.18, 0.08, 0.18, 0.08), label="a2_strat"
    )
    s.add_down_chevron(cb.cx, strat_b.bottom + 0.04, w=0.50, h=0.30, color=pri)

    p_cols = rest.split_h([1, 1, 1, 1], gap=0.34)
    p4_specs = [
        ("高密换能阵列", "res_hardware_bench.png", ["64×64 复合阵元", "256 通道并行激励"]),
        ("PINN 逆全息", "meth_hologram_sq.png", ["内嵌可微衍射算子", "!!0.65 ms 实时求解!!"]),
        ("双涡旋势阱", "rq_ch2.png", ["反向双涡旋高刚度", "按脉动流前馈调幅"]),
        ("同孔径 MPC", "mpc_clean.png", ["收发交织消除盲区", "!!<15 μm 闭环跟踪!!"]),
    ]
    for idx, (pt, pf, pbs) in enumerate(p4_specs):
        pin = s.add_ls_blue_frame(p_cols[idx], pt, badge_pt=18.5, pad_inner=(0.10, 0.10, 0.10, 0.10))
        fb, tb = pin.split_v([0.58, 0.42], gap=0.06)
        s.add_figure(fb, fig_fn(pf), label=f"a2_f_{idx}")
        s.add_shape(tb, paragraphs=pbs, font_pt=17.2, bold=True, align="c", valign="ctr", line_spacing=1.28, pad=(0, 0, 0, 0), label=f"a2_t_{idx}")
        if idx < 3:
            s.add_right_chevron(p_cols[idx].right + 0.04, rest.cy + 0.12, w=0.26, h=0.28, color=pri)

    # =========================================================================
    # 10. METH-01: [左硬件框 ➕ 右算法框] ⬇ 下方结果与方程框
    # =========================================================================
    s = deck.new_slide()
    s.mount_ls_header("研究内容一：物理内嵌自监督逆全息方法", page_label="10")
    cb = Box(0.48, 1.12, 12.37, 5.76)
    top_ban, rest = cb.cut_top(0.50, gap=0.14)
    mid_area, bot_ban = rest.cut_bottom(0.50, gap=0.14)
    s.add_takeaway_banner(top_ban, "融合高密压电微纳阵列与物理内嵌神经网络，攻克跨异质层亚毫秒声场重构难题", solid=True)

    upper_row, lower_row = mid_area.split_v([0.52, 0.48], gap=0.40)
    u_left, u_right = upper_row.split_h([0.48, 0.52], gap=0.58)
    in_ul = s.add_ls_knockout_frame(u_left, "高密压电声窗与阵元设计", title_color="000000", title_pt=20.0)
    s.add_figure(in_ul, fig_fn("meth_struct_cad.png"), label="m1_cad")
    s.add_plus_sign(u_left.right + 0.29, upper_row.cy + 0.08, size=0.42, color=pri)

    in_ur = s.add_ls_knockout_frame(u_right, "同孔径感知与物理内嵌逆求解", title_color="000000", title_pt=20.0)
    s.add_figure(in_ur, fig_fn("mpc_wide.png"), label="m1_mpc")
    s.add_down_chevron(cb.cx, upper_row.bottom + 0.04, w=0.52, h=0.32, color=pri)

    in_low = s.add_ls_knockout_frame(lower_row, "跨异质仿体层双声涡旋全息构建与核心方程", title_color="000000", title_pt=20.0)
    low_f, low_eq = in_low.split_h([0.48, 0.52], gap=0.30)
    s.add_figure(low_f, fig_fn("meth_hologram_wide.png"), label="m1_sim")
    eq_top, eq_kpi = low_eq.split_v([0.56, 0.44], gap=0.06)
    s.add_figure(eq_top, fig_fn("eq_dynamics.png"), label="m1_eq")
    s.add_shape(eq_kpi, paragraphs=["求解 !!0.65 ms!!  ·  信噪比 !!26.4 dB!!  ·  效率 @@84.2%@@"],
                font_pt=17.5, bold=True, align="c", valign="ctr", pad=(0, 0, 0, 0), label="m1_kpi")
    s.add_takeaway_banner(bot_ban, "相控全息系统支持以最高 1000 Hz 刷新率实时构建超分辨率三维声涡旋势场", solid=True)

    # =========================================================================
    # 11. METH-02: 左正反方案对照 ➔ 右仿真验证与三联大指标 (Left Contrast ➔ Right Sim)
    # =========================================================================
    s = deck.new_slide()
    s.mount_ls_header("研究内容一技术路线：自监督逆求解机制对比", page_label="11")
    cb = Box(0.48, 1.12, 12.37, 5.76)
    mid_b, bot_ban = cb.cut_bottom(0.50, gap=0.16)
    left_b, right_b = mid_b.split_h([0.46, 0.54], gap=0.56)

    l_top, l_bot = left_b.split_v([0.46, 0.54], gap=0.36)
    in_bad = s.add_ls_knockout_frame(l_top, "传统 GS 迭代法局限", title_color="000000", title_pt=20.0)
    s.add_bullets(in_bad, [
        "需 30–50 轮交替投影，耗时 !!> 50 ms!!",
        "零压核散斑严重，组织形变需全量重算",
    ], font_pt=17.8, bullet_color=acc, line_spacing=1.28, space_after_pt=6.0, valign="ctr", label="m2_bad")

    s.add_down_chevron(left_b.cx, l_top.bottom + 0.03, w=0.42, h=0.28, color=pri)

    in_good = s.add_ls_blue_frame(l_bot, "本文物理内嵌网络 (PINN-AH)", badge_pt=19.0)
    s.add_bullets(in_good, [
        "**衍射算子内嵌**：免真值相位标签自监督训练",
        "**回波在线微调**：实时补偿透射相差 Δφ̂",
        "**单步前向推理**：单帧耗时 !!0.65 ms (提速 70×)!!",
    ], font_pt=17.2, bullet_color=pri, line_spacing=1.26, space_after_pt=5.0, valign="ctr", label="m2_good")

    s.add_notched_arrow(left_b.right + 0.07, mid_b.cy + 0.08, w=0.42, h=0.36, color=pri)

    in_r = s.add_ls_blue_frame(right_b, "双声涡旋重构仿真与指标", badge_pt=19.5)
    rf_t, rf_b = in_r.split_v([0.66, 0.34], gap=0.12)
    s.add_figure(rf_t, fig_fn("meth_hologram_sim.png"), label="m2_sim")
    k_cols = rf_b.split_h([1, 1, 1], gap=0.14)
    for i, (kt, kv) in enumerate([("单帧耗时", "!!0.65 ms!!"), ("重构 PSNR", "@@26.4 dB@@"), ("主瓣效率", "@@84.2%@@")]):
        s.add_shape(k_cols[i], prst="roundRect", adj_val=6000, fill="FFFFFF", border="000000", border_pt=1.0,
                    paragraphs=[kt, kv], font_pt=18.0, bold=True, align="c", valign="ctr", line_spacing=1.25, label=f"m2_k_{i}")
    s.add_takeaway_banner(bot_ban, "无需离线真值相位监督，单步前向推理即可满足千赫兹脉动流实时闭环带宽需求", solid=True)

    # =========================================================================
    # 12. METH-03: 三步因果递进路线 (Step I ➔ Step II ➔ Step III + Bottom Control Banner)
    # =========================================================================
    s = deck.new_slide()
    s.mount_ls_header("研究内容二技术路线：相差标定—势阱合成—安全闭锁", page_label="12")
    cb = Box(0.48, 1.12, 12.37, 5.76)
    top_b, rest = cb.cut_top(0.48, gap=0.14)
    steps_b, bot_ban = rest.cut_bottom(0.50, gap=0.16)
    s.add_lead_box(top_b, "遵循**“先校正介质相差、再合成抗冲刷势阱、最后施加温升闭锁”**的三步因果递进路线：", font_pt=19.5)

    scols = steps_b.split_h([1, 1, 1], gap=0.42)
    m3_steps = [
        ("步骤一：回波相差标定", "rq_ch1.png", ["导引脉冲提取互相关时延", "焦斑恢复衍射极限 !!1.08 λ!!"]),
        ("步骤二：双涡旋前馈合成", "rq_ch2.png", ["构建 l=±2 反向双涡旋阱", "按心搏流速峰值前馈调幅"]),
        ("步骤三：声热监测与闭锁", "rq_ch3.png", ["Pennes 方程递推焦点温升", "逼近 !!41.5 °C!! 自动降占空比"]),
    ]
    for idx, (st_t, st_f, st_b) in enumerate(m3_steps):
        sin = s.add_ls_blue_frame(scols[idx], st_t, badge_pt=19.0, pad_inner=(0.12, 0.12, 0.12, 0.12))
        fb, tb = sin.split_v([0.58, 0.42], gap=0.08)
        s.add_figure(fb, fig_fn(st_f), label=f"m3_f_{idx}")
        s.add_bullets(tb, st_b, font_pt=17.5, line_spacing=1.24, space_after_pt=4.0, valign="ctr", label=f"m3_t_{idx}")
        if idx < 2:
            s.add_notched_arrow(scols[idx].right + 0.04, steps_b.cy + 0.10, w=0.34, h=0.32, color=pri)
    s.add_takeaway_banner(bot_ban, "解耦对照设计：分设无相差标定、无流场前馈与等剂量闭环三组剥离各步贡献", solid=True)

    # =========================================================================
    # 13. RES-01: 左自主研发装置大图 ➔ 右声场性能超越对比表
    # =========================================================================
    s = deck.new_slide()
    s.mount_ls_header("前期成果1：自主研制高密相控全息声操控平台", page_label="13")
    cb = Box(0.48, 1.10, 12.37, 5.78)
    prob_b, rest = cb.cut_top(0.84, gap=0.14)
    mid_b, bot_ban = rest.cut_bottom(0.50, gap=0.16)
    s.add_shape(
        prob_b,
        paragraphs=[
            "@@问题@@：如何突破商用换能器通道数限制，跨深层组织生成高自由度动态复杂声场？",
            "@@思路@@：自主研发二维 1-3 压电复合探头与 256-FPGA 并行相位激励系统。",
        ],
        font_pt=19.5, color="000000", line_spacing=1.24, space_after_pt=4.0, valign="ctr", pad=(0, 0, 0, 0), label="r1_prob"
    )
    left_b, right_b = mid_b.split_h([0.47, 0.53], gap=0.56)
    in_l = s.add_ls_knockout_frame(left_b, "全自主研发全息声操控台", title_color="000000", title_pt=20.5)
    s.add_figure(in_l, fig_fn("res_hardware_bench.png"), label="r1_bench")
    s.add_notched_arrow(left_b.right + 0.07, mid_b.cy + 0.08, w=0.42, h=0.36, color=pri)

    in_r = s.add_ls_knockout_frame(right_b, "声场生成核心性能对比", title_color="000000", title_pt=20.5, pad_inner=(0.14, 0.14, 0.14, 0.12))
    s.add_three_line_table(
        in_r,
        ["性能指标", "商用换能器", "现有声镊", "本课题平台"],
        [
            ["工作焦距", "75 mm 固定", "10–25 mm", "!!25–65 mm!!"],
            ["声场模式", "单焦点", "离散多焦点", "!!任意三维涡旋!!"],
            ["刷新频率", "不支持", "100–300 Hz", "!!1000 Hz!!"],
            ["跨层误差", "> 180 μm", "86.4 μm", "!!11.8 μm!!"],
        ],
        col_weights=[1.05, 1.0, 1.0, 1.2], highlight_rows=[2, 3], font_pt=17.0, header_pt=18.0, label="r1_tbl"
    )
    s.add_takeaway_banner(bot_ban, "前期硬件平台与高速相位驱动成果已发表代表性期刊论文并获发明专利授权", solid=True)

    # =========================================================================
    # 14. RES-02: 左正反序列帧对照 ➔ 右三维误差曲线与突破指标
    # =========================================================================
    s = deck.new_slide()
    s.mount_ls_header("前期成果2：脉动流冲击下闭环双涡旋抗冲刷实证", page_label="14")
    cb = Box(0.48, 1.10, 12.37, 5.78)
    prob_b, rest = cb.cut_top(0.84, gap=0.14)
    mid_b, bot_ban = rest.cut_bottom(0.50, gap=0.16)
    s.add_shape(
        prob_b,
        paragraphs=[
            "@@问题@@：高速心搏脉动流（> 15 cm/s）下如何克服非定常拖曳力导致的微粒冲刷脱锁？",
            "@@思路@@：在线辨识跨层透射相差，结合多普勒流速前馈实时调幅反向双声涡旋势阱。",
        ],
        font_pt=19.5, color="000000", line_spacing=1.25, space_after_pt=4.0, valign="ctr", pad=(0, 0, 0, 0), label="r2_prob"
    )
    c_seq, c_crv = mid_b.split_h([0.54, 0.46], gap=0.56)
    in_seq = s.add_ls_blue_frame(c_seq, "开环聚焦 vs 闭环全息序列帧", badge_pt=19.5, pad_inner=(0.14, 0.10, 0.14, 0.10))
    sq1_lbl, sq1_f, sq2_lbl, sq2_f = in_seq.split_v([0.15, 0.35, 0.15, 0.35], gap=0.04)
    s.add_shape(sq1_lbl, paragraphs=["传统开环单焦点（5 s 脱锁，偏移 >210 μm）"], font_pt=17.5, bold=True, color="000000", valign="b", pad=(0, 0, 0, 0), label="r2_l1")
    s.add_figure(sq1_f, fig_fn("res_seq_base.png"), label="r2_f1")
    s.add_shape(sq2_lbl, paragraphs=["!!本文闭环双声涡旋（10 s 稳锁，<15 μm）!!"], font_pt=17.5, bold=True, valign="b", pad=(0, 0, 0, 0), label="r2_l2")
    s.add_figure(sq2_f, fig_fn("res_seq_ours.png"), label="r2_f2")

    s.add_notched_arrow(c_seq.right + 0.08, mid_b.cy + 0.08, w=0.40, h=0.36, color=pri)

    in_crv = s.add_ls_blue_frame(c_crv, "三维定位误差定量对比", badge_pt=19.5, pad_inner=(0.14, 0.10, 0.14, 0.10))
    cf_b, ct_b = in_crv.split_v([0.72, 0.28], gap=0.06)
    s.add_figure(cf_b, fig_fn("res_tracking_curve.png"), label="r2_crv")
    s.add_shape(ct_b, paragraphs=["• 稳态均方误差降至 !!11.8 ± 2.4 μm!!", "• 收缩期峰值过冲抑制比达 @@73.6%@@"],
                font_pt=17.5, bold=True, color="000000", line_spacing=1.24, space_after_pt=3.0, valign="ctr", pad=(0.08, 0, 0, 0), label="r2_stat")
    s.add_takeaway_banner(bot_ban, "闭环双声涡旋有效克服脉动剪切流冲击，将抗冲刷临界流速上限提升 3.2 倍", solid=True)

    # =========================================================================
    # 15. RES-03: [左上声场实测 ⬇ 左下定量结论框] ➔ 右 2×2 多维评估曲线矩阵
    # =========================================================================
    s = deck.new_slide()
    s.mount_ls_header("前期成果3：全息形态声场高纯度分选与热安全验证", page_label="15")
    cb = Box(0.48, 1.12, 12.37, 5.76)
    left_b, right_b = cb.split_h([0.43, 0.57], gap=0.56)

    lv_b, lc_b = left_b.split_v([0.48, 0.52], gap=0.38)
    in_lv = s.add_ls_knockout_frame(lv_b, "双涡旋势场实测", title_color="000000", title_pt=19.5, pad_inner=(0.10, 0.08, 0.10, 0.08))
    s.add_figure(in_lv, fig_fn("meth_hologram_sim.png"), label="r3_vis")
    s.add_down_chevron(left_b.cx, lv_b.bottom + 0.04, w=0.44, h=0.28, color=pri)

    in_lc = s.add_ls_blue_frame(lc_b, "核心实验定量结论", badge_pt=19.5, pad_inner=(0.14, 0.12, 0.12, 0.10))
    s.add_bullets(in_lc, [
        "**特异分选**：回收 !!93.0%!!，纯度 !!96.2%!!",
        "**理论吻合**：实测与预测 `R² = 0.986`",
        "**模块消融**：去前馈捕获率降 `27.8%`",
        "**热安全性**：60 mm 处峰值 `41.5 °C`",
    ], font_pt=17.5, bullet_color=pri, line_spacing=1.22, space_after_pt=3.5, valign="ctr", label="r3_conc")

    s.add_notched_arrow(left_b.right + 0.07, cb.cy + 0.08, w=0.42, h=0.36, color=pri)

    in_r = s.add_ls_blue_frame(right_b, "多维性能评估与消融对照 (Mean ± SD)", badge_pt=19.5, pad_inner=(0.10, 0.08, 0.10, 0.08))
    s.add_figure(in_r, fig_fn("res_grid_curves.png"), label="r3_grid")

    # =========================================================================
    # 16. RES-04: 左多场景/活体对照组拼版 ➔ 右统计检验表与边界说明
    # =========================================================================
    s = deck.new_slide()
    s.mount_ls_header("前期成果4：离体脉动仿体与活体微血管调控预实验", page_label="16")
    cb = Box(0.48, 1.12, 12.37, 5.76)
    mid_b, bot_ban = cb.cut_bottom(0.50, gap=0.16)
    left_m, right_m = mid_b.split_h([0.56, 0.44], gap=0.54)

    in_m = s.add_ls_blue_frame(left_m, "等声能剂量下开环 vs 闭环显微对照", badge_pt=19.5, pad_inner=(0.10, 0.08, 0.10, 0.08))
    s.add_figure(in_m, fig_fn("res_vivo_matrix.png"), label="r4_mat")
    s.add_notched_arrow(left_m.right + 0.07, mid_b.cy + 0.08, w=0.40, h=0.36, color=acc)

    in_r = s.add_ls_knockout_frame(right_m, "活体兔耳静脉对照统计 (N=6)", title_color="000000", title_pt=19.5, pad_inner=(0.12, 0.12, 0.12, 0.10))
    rt_tbl, rt_b = in_r.split_v([0.62, 0.38], gap=0.10)
    s.add_three_line_table(
        rt_tbl,
        ["分组", "驻留率", "撤场恢复", "热损伤"],
        [
            ["空白组", "—", "—", "0 / 6"],
            ["开环组", "34.2%", "> 420 s", "2 / 6"],
            ["闭环组", "!!91.8%!!", "!!< 180 s!!", "!!0 / 6!!"],
        ],
        col_weights=[1.0, 0.95, 1.05, 0.9], highlight_rows=[2], font_pt=16.5, header_pt=17.0, label="r4_tbl"
    )
    s.add_bullets(rt_b, [
        "显著优于开环组 (`p = 0.0022`)",
        "**边界**：深部长周期留待后续验证",
    ], font_pt=17.5, line_spacing=1.22, space_after_pt=3.5, valign="ctr", label="r4_note")
    s.add_takeaway_banner(bot_ban, "等声能剂量对照实证了闭环安全性与驻留优势，同时明确了后续深部验证边界", solid=True)

    # =========================================================================
    # 17. SUM-01: 三立柱“挑战 ⬇ 创新成果 ⬇ 代表作与验证场景”总览
    # =========================================================================
    s = deck.new_slide()
    s.mount_ls_header("阶段性主要学术成绩总览", page_label="17")
    cb = Box(0.48, 1.12, 12.37, 5.76)
    top_3, bot_app = cb.cut_bottom(1.08, gap=0.38)
    scols = top_3.split_h([1, 1, 1], gap=0.30)

    sum13 = [
        ("挑战1", "复杂声场生成受限", "成果1：发明了", "高密相控全息与 PINN", "代表作 I (期刊, 2024)\n国家发明专利 2 项"),
        ("挑战2", "流固声耦合机理不明", "成果2：揭示了", "双声涡旋边界抗冲刷律", "代表作 II (期刊, 2025)\n入选封面亮点报道"),
        ("挑战3", "深部受限空间闭环缺失", "成果3：构建了", "同孔径多普勒 MPC 闭环", "代表作 III (顶会, 2025)\n获最佳论文提名"),
    ]
    for idx, (ch_b, ch_t, res_k, res_bar, pubs) in enumerate(sum13):
        b1, rest1 = scols[idx].cut_top(1.12, gap=0.32)
        b2, b3 = rest1.cut_bottom(0.98, gap=0.08)

        in1 = s.add_ls_blue_frame(b1, ch_b, badge_pt=20.0, pad_inner=(0.10, 0.08, 0.10, 0.06))
        s.add_shape(in1, paragraphs=[ch_t], font_pt=19.5, color="000000", bold=True, align="c", valign="ctr", label=f"s17_c_{idx}")
        s.add_down_chevron(scols[idx].cx, b1.bottom + 0.03, w=0.44, h=0.28, color=pri)

        in2 = s.add_ls_knockout_frame(b2, res_k, title_color=acc, title_pt=20.5, pad_inner=(0.06, 0.08, 0.06, 0.08))
        s.add_shape(in2, prst="rect", fill=pri, paragraphs=[res_bar], font_pt=18.5, color="FFFFFF", bold=True,
                    align="c", valign="ctr", label=f"s17_r_{idx}")

        s.add_shape(b3, paragraphs=pubs.split("\n"), font_pt=17.5, color=acc, bold=True, serif=True,
                    align="c", valign="ctr", line_spacing=1.22, label=f"s17_p_{idx}")

    s.add_down_chevron(cb.cx, top_3.bottom + 0.03, w=0.50, h=0.30, color=pri)
    in_app = s.add_ls_blue_frame(bot_app, "非侵入深部微介入验证场景", badge_pt=19.5, pad_inner=(0.16, 0.08, 0.16, 0.06))
    s.add_shape(in_app, paragraphs=["微血栓靶向声学溶栓   ·   脉动微血管可逆血流调控   ·   受限腔道柔性微夹具闭环操作"],
                font_pt=19.5, color="000000", bold=True, align="c", valign="ctr", label="s17_app")

    # =========================================================================
    # 18. SUM-02: 针对三大关键科学问题的独特思路与创新小结
    # =========================================================================
    s = deck.new_slide()
    s.mount_ls_header("拟采取的独特研究思路及创新小结", page_label="18")
    cb = Box(0.48, 1.10, 12.37, 5.78)
    top_ban, rows_b = cb.cut_top(0.50, gap=0.18)
    s.add_takeaway_banner(top_ban, "深部脉动流环境下全息超声同孔径感知—控制闭环体系", solid=True)

    r_list = rows_b.split_v([1, 1, 1], gap=0.16)
    p33_rows = [
        ("针对跨异质层声波前逆求解的关键科学问题", [
            "提出融合界面散射回波互相关标定与可微衍射算子的自监督逆全息框架",
            "!!创新指标!!：免相位真值监督，单帧三维相位推理压缩至 **0.65 ms**，跨层重构 **PSNR 达 26.4 dB**",
        ]),
        ("针对非定常脉动流声阱抗冲刷驻留的关键科学问题", [
            "揭示搏动剪切流边界层内反向双声涡旋角动量传递与临界脱锁标度律",
            "!!创新指标!!：结合心搏流速前馈调幅，在 **20 cm/s** 脉动流下稳健驻留且组织温升 **< 41.5 °C**",
        ]),
        ("针对同孔径受限观测闭环可控性的关键科学问题", [
            "首创收发时隙正交交织多普勒状态估计与热/声压双硬约束滚动时域控制",
            "!!创新指标!!：摆脱外部光学视窗依赖，在 **≥ 50 mm** 深度实现三维轨迹闭环误差 **11.8 ± 2.4 μm**",
        ]),
    ]
    for i, (q_hdr, blts) in enumerate(p33_rows):
        lb, rb = r_list[i].cut_left(3.55, gap=0.46)
        s.add_shape(lb, prst="roundRect", adj_val=8000, fill=pri,
                    paragraphs=[q_hdr], font_pt=18.5, color="FFFFFF", bold=True, align="c", valign="ctr",
                    line_spacing=1.25, pad=(0.14, 0.06, 0.14, 0.06), label=f"s18_l_{i}")
        s.add_notched_arrow(lb.right + 0.05, lb.cy, w=0.36, h=0.32, color=acc if i == 2 else pri)
        s.add_shape(rb, prst="roundRect", adj_val=5000, fill="FFFFFF", border="000000", border_pt=1.0,
                    is_container=True, label=f"s18_rf_{i}")
        s.add_bullets(rb.inset(0.14, 0.08), blts, font_pt=17.5, bullet="▪", bullet_color=pri,
                      line_spacing=1.25, space_after_pt=4.0, valign="ctr", label=f"s18_r_{i}")

    # =========================================================================
    # 19. PLAN-01: 水平四阶段时间轴 ⬇ 阶段目标胶囊 + 缩略图 ⬇ 最终目标框
    # =========================================================================
    s = deck.new_slide()
    s.mount_ls_header("研究计划与阶段里程碑判据", page_label="19")
    cb = Box(0.48, 1.12, 12.37, 5.76)
    tl_area, goal_b = cb.cut_bottom(0.88, gap=0.18)

    axis_y = tl_area.y + 0.46
    s.add_line(tl_area.x + 0.2, axis_y, tl_area.right - 0.2, axis_y, color=pri, width_pt=3.0, arrow_end=True, is_chrome=True)
    st_cols = tl_area.split_h([1, 1, 1, 1], gap=0.22)
    p21_stages = [
        ("第一阶段 (26.09–27.02)", "同孔径相差标定", "rq_ch1.png", "肋骨偏差 !!<0.25λ!!"),
        ("第二阶段 (27.03–27.08)", "脉动流 MPC 联调", "mpc_clean.png", "20cm/s !!零脱锁!!"),
        ("第三阶段 (27.09–28.02)", "活体深部血管对照", "res_vivo_matrix.png", "活体 !!N≥8 零热损!!"),
        ("第四阶段 (28.03–28.06)", "系统集成与答辩", "res_grid_curves.png", "开源库 + !!学位答辩!!"),
    ]
    for i, (t_lbl, s_pill, s_fig, s_gate) in enumerate(p21_stages):
        col = st_cols[i]
        s.add_shape(Box(col.x, tl_area.y, col.w, 0.34), paragraphs=[f"**{t_lbl}**"], font_pt=17.5, color="000000",
                    align="c", valign="ctr", pad=(0, 0, 0, 0), label=f"p19_t_{i}")
        s.add_shape(Box(col.cx - 0.12, axis_y - 0.12, 0.24, 0.24), prst="ellipse",
                    fill=acc if i == 2 else pri, is_chrome=True, label=f"p19_dot_{i}")
        s.add_down_chevron(col.cx, axis_y + 0.16, w=0.34, h=0.24, color=pri)

        card_b = Box(col.x, axis_y + 0.46, col.w, tl_area.bottom - (axis_y + 0.46))
        cin = s.add_ls_blue_frame(card_b, s_pill, badge_pt=17.5, pad_inner=(0.08, 0.08, 0.08, 0.08))
        fb, gb = cin.split_v([0.66, 0.34], gap=0.06)
        s.add_figure(fb, fig_fn(s_fig), label=f"p19_f_{i}")
        s.add_shape(gb, paragraphs=[s_gate], font_pt=17.5, bold=True, color="000000", align="c", valign="ctr", pad=(0, 0, 0, 0), label=f"p19_g_{i}")

    s.add_shape(
        goal_b, prst="roundRect", adj_val=6000, fill="FFFFFF", border="000000", border_pt=1.4,
        paragraphs=[
            "@@最终验证闭环@@：前期已发表工作不再重复列入计划；未来 22 个月聚焦攻克**同孔径收发感知**与**活体深部血管解耦对照验证**。"
        ],
        font_pt=18.5, color="000000", align="c", valign="ctr", pad=(0.16, 0.06, 0.16, 0.06), label="p19_goal"
    )

    # =========================================================================
    # 20. PLAN-02: 三维度定量预期成果 ◄── 右侧风险与备选预案保障
    # =========================================================================
    s = deck.new_slide()
    s.mount_ls_header("预期成果与关键技术风险预案", page_label="20")
    cb = Box(0.48, 1.14, 12.37, 5.74)
    left_b, right_b = cb.split_h([0.58, 0.42], gap=0.54)

    d_rows = left_b.split_v([1, 1, 1], gap=0.20)
    p34_delivs = [
        ("一、基础理论与算法", [
            "建立跨异质层逆全息与双涡旋动力学模型，误差 !!< 8%!!",
            "开源 PINN 逆求解与 MPC 实时控制库（周期 !!≤ 1.0 ms!!）",
        ]),
        ("二、原型设备与验证", [
            "研制收发一体闭环超声原型，穿透 !!≥ 50 mm!!、精度 !!≤ 15 μm!!",
            "完成活体动物深部血管对照验证 (N≥8)，温升 !!< 42.0 °C!!",
        ]),
        ("三、论文与知识产权", [
            "在 *IEEE T-RO*, *IEEE TBME* 等旗舰期刊发表论文 **2–3 篇**",
            "申请国家发明专利 **2 项**以上，建成开源基准数据集",
        ]),
    ]
    for i, (dt, dbs) in enumerate(p34_delivs):
        din = s.add_ls_blue_frame(d_rows[i], dt, badge_pt=18.5, pad_inner=(0.14, 0.10, 0.12, 0.08))
        s.add_bullets(din, dbs, font_pt=17.0, line_spacing=1.25, space_after_pt=4.0, valign="ctr", label=f"p20_d_{i}")

    s.add_left_chevron(left_b.right + 0.08, cb.cy + 0.08, w=0.38, h=0.36, color=acc)

    rin = s.add_ls_knockout_frame(right_b, "关键风险与备选工程预案", title_color=acc, title_pt=19.5, pad_inner=(0.14, 0.14, 0.14, 0.14))
    r1_b, r2_b = rin.split_v([1, 1], gap=0.18)
    s.add_shape(r1_b, prst="roundRect", adj_val=6000, fill="FFFFFF", border="000000", border_pt=1.0,
                paragraphs=["!!风险1：肋骨遮挡致孔径损失 >35%!!", "**备选预案**：启用子孔径稀疏阵元自适应加权激活，关闭声影区阵元并重分配肋间功率。"],
                font_pt=17.0, color="000000", line_spacing=1.28, space_after_pt=6.0, valign="ctr", pad=(0.14, 0.08, 0.14, 0.08), label="p20_r1")
    s.add_shape(r2_b, prst="roundRect", adj_val=6000, fill="FFFFFF", border="000000", border_pt=1.0,
                paragraphs=["!!风险2：深部微粒散射回波 <6 dB!!", "**备选预案**：引入生物相容微泡谐波核，利用二次非线性谐波将回波信杂比提升 **15–20 dB**。"],
                font_pt=17.0, color="000000", line_spacing=1.28, space_after_pt=6.0, valign="ctr", pad=(0.14, 0.08, 0.14, 0.08), label="p20_r2")

    return deck


def main():
    parser = argparse.ArgumentParser(description="Build all 20 Academic PPT Recipe Cards (v4)")
    parser.add_argument("--fig-dir", default="", help="Directory containing figure PNGs (auto-generated if omitted)")
    parser.add_argument("--fallback-fig-dir", default="", help="Optional fallback figure directory")
    parser.add_argument("--theme", default=os.path.join(SKILL_ROOT, "themes", "nsfc_blue.json"), help="Theme JSON path")
    parser.add_argument("--out-pptx", required=True, help="Output PPTX path")
    parser.add_argument("--preview-dir", default="", help="Optional preview PNG output directory")
    args = parser.parse_args()

    fig_dir = args.fig_dir or os.path.join(tempfile.gettempdir(), "academic_ppt_demo_figs")
    if not os.path.exists(os.path.join(fig_dir, "bg_mod_1.png")):
        ensure_demo_figures(fig_dir)

    def fig_fn(name: str) -> str:
        p1 = os.path.join(fig_dir, name)
        if os.path.exists(p1):
            return p1
        if args.fallback_fig_dir:
            p2 = os.path.join(args.fallback_fig_dir, name)
            if os.path.exists(p2):
                return p2
        ensure_demo_figures(fig_dir)
        if os.path.exists(p1):
            return p1
        raise FileNotFoundError(f"Figure '{name}' not found in {fig_dir}")

    theme = Theme.from_json(args.theme) if os.path.exists(args.theme) else Theme()
    deck = build_all_20_v4(fig_fn, theme)
    errs, warns = deck.lint()
    print(f"LINT: {len(errs)} errors, {len(warns)} warnings")
    for e in errs:
        print("  ERR :", e)
    for w in warns:
        print("  WARN:", w)
    deck.save(args.out_pptx)
    if args.preview_dir:
        pngs = render_pptx_previews(args.out_pptx, args.preview_dir, dpi=180, prefix="card_p")
        print(f"Rendered {len(pngs)} preview slides to {args.preview_dir}")


if __name__ == "__main__":
    main()
