#!/usr/bin/env python3
"""
generate_demo_figures.py — Synthesize crisp, publication-grade 300-DPI scientific demo figures
(pure #FFFFFF backgrounds, closed 4-sided scientific axes, inward ticks, borderless Venn,
and LaTeX-style MathText equations) for `build_20_recipe_cards.py`.

Allows anyone cloning the repository to run `build_20_recipe_cards.py` out-of-the-box
with zero external figure assets required.
"""
import os
import tempfile

os.environ.setdefault("MPLCONFIGDIR", os.path.join(tempfile.gettempdir(), "mpl_academic_ppt"))

import numpy as np
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import Circle, FancyBboxPatch, FancyArrowPatch, Rectangle

PRI = "#02549D"
ACC = "#C00000"
TEAL = "#0F766E"
INK = "#000000"
GRAY = "#64748B"


def _sci_ax(ax, xlabel="", ylabel="", title=""):
    ax.set_facecolor("#FFFFFF")
    for sp in ax.spines.values():
        sp.set_visible(True)
        sp.set_color(INK)
        sp.set_linewidth(1.15)
    ax.tick_params(direction="in", top=True, right=True, labelsize=10, width=1.0, length=4)
    if xlabel:
        ax.set_xlabel(xlabel, fontsize=11, fontweight="bold", labelpad=4)
    if ylabel:
        ax.set_ylabel(ylabel, fontsize=11, fontweight="bold", labelpad=4)
    if title:
        ax.set_title(title, fontsize=11.5, fontweight="bold", pad=6)


def _save(fig, path: str):
    fig.savefig(path, dpi=240, facecolor="#FFFFFF", edgecolor="none", bbox_inches="tight", pad_inches=0.05)
    plt.close(fig)


def ensure_demo_figures(out_dir: str) -> str:
    os.makedirs(out_dir, exist_ok=True)
    plt.rcParams["font.sans-serif"] = ["Arial", "DejaVu Sans"]
    plt.rcParams["mathtext.fontset"] = "stix"
    plt.rcParams["axes.unicode_minus"] = False

    x = np.linspace(-2.2, 2.2, 180)
    y = np.linspace(-1.8, 1.8, 150)
    X, Y = np.meshgrid(x, y)
    R = np.sqrt(X**2 + Y**2) + 1e-6
    TH = np.arctan2(Y, X)

    # 1. bg_mod_1..4 (ar ~ 1.18)
    for idx in range(1, 5):
        fig, ax = plt.subplots(figsize=(3.6, 3.05))
        _sci_ax(ax, "x (mm)", "z (mm)")
        if idx == 1:
            t = np.linspace(-2, 1.4, 80)
            ax.plot(t, 0.35 * np.sin(1.8 * t), color=GRAY, lw=4.0, label="Rigid Guidewire")
            ax.scatter([1.4], [0.35 * np.sin(1.8 * 1.4)], color=ACC, s=90, zorder=5)
            ax.axhline(0.75, color=INK, ls="--", lw=1.2)
            ax.axhline(-0.75, color=INK, ls="--", lw=1.2)
        elif idx == 2:
            B = 1.0 / ((X + 1.8) ** 2 + Y**2 + 0.8) ** 2
            ax.contourf(X, Y, B, levels=14, cmap="Blues")
            ax.contour(X, Y, B, levels=6, colors=PRI, linewidths=0.8)
        elif idx == 3:
            P = np.exp(-(X**2 + Y**2) / 0.32)
            ax.contourf(X, Y, P, levels=14, cmap="OrRd")
            ax.annotate("Drift", xy=(1.2, 0.1), xytext=(0.1, 0.1),
                        arrowprops=dict(arrowstyle="->", color=ACC, lw=2.0), fontsize=11, fontweight="bold", color=ACC)
        else:
            V = (R**2) * np.exp(-R**2 / 0.55) * (1 + 0.35 * np.cos(2 * TH))
            ax.contourf(X, Y, V, levels=16, cmap="RdYlBu_r")
            ax.scatter([0], [0], color="#FFFFFF", edgecolor=INK, s=75, lw=1.8, zorder=5)
        ax.set_xlim(-2.1, 2.1)
        ax.set_ylim(-1.7, 1.7)
        _save(fig, os.path.join(out_dir, f"bg_mod_{idx}.png"))

    # 2. bg_interface_mech.png (ar ~ 1.25)
    fig, ax = plt.subplots(figsize=(5.0, 4.0))
    _sci_ax(ax, "Lateral x (mm)", "Depth z (mm)", "Heterogeneous Tissue - Pulsatile Vessel Coupling")
    ax.axhspan(0, 14, color="#E2E8F0", alpha=0.55, label="Heterogeneous Layer")
    ax.axhspan(24, 38, color="#FEE2E2", alpha=0.65, label="Pulsatile Lumen")
    for xi in np.linspace(-12, 12, 9):
        ax.plot([xi, xi * 0.22], [0, 31], color=PRI, alpha=0.65, lw=1.4)
    zz = np.linspace(24, 38, 60)
    vx = -10 + 9.5 * (1 - ((zz - 31) / 7.0) ** 2)
    ax.plot(vx, zz, color=ACC, lw=2.4, label="Velocity Profile u(z)")
    ax.scatter([0], [31], color=ACC, s=110, zorder=6, label="Target Micro-agent")
    ax.set_xlim(-15, 15)
    ax.set_ylim(45, 0)
    ax.legend(frameon=False, fontsize=9.5, loc="lower right")
    _save(fig, os.path.join(out_dir, "bg_interface_mech.png"))

    # 3. rw_quadrant.png (ar ~ 1.25)
    fig, ax = plt.subplots(figsize=(5.0, 4.0))
    _sci_ax(ax, "Field Programmability & DOF (Hz)", "Closed-Loop Robustness in Flow", "2D Research Positioning")
    ax.axvline(5.0, color=GRAY, ls="--", lw=1.0)
    ax.axhline(5.0, color=GRAY, ls="--", lw=1.0)
    pts = [
        (1.9, 2.3, "Static Hologram ('16)", GRAY, 90, "left", 0.22, 0.25),
        (3.0, 6.8, "Magnetic Servo ('22)", TEAL, 100, "left", 0.22, 0.25),
        (6.3, 3.0, "Open-Loop Array ('24)", PRI, 105, "left", 0.20, -0.45),
        (4.0, 4.6, "Single-Focus US ('23)", GRAY, 95, "left", 0.22, 0.22),
        (8.7, 8.7, "Ours (PINN + MPC)", ACC, 210, "right", -0.28, -0.15),
    ]
    for px, py, lbl, c, sz, ha_v, dx, dy in pts:
        ax.scatter([px], [py], color=c, s=sz, zorder=5, edgecolor=INK, linewidth=1.1)
        ax.text(px + dx, py + dy, lbl, ha=ha_v, fontsize=10,
                fontweight="bold" if c == ACC else "normal", color=c if c == ACC else INK)
    ax.set_xlim(0.5, 10.2)
    ax.set_ylim(0.5, 10.2)
    _save(fig, os.path.join(out_dir, "rw_quadrant.png"))

    # 4. rq_ch1..3.png (ar ~ 1.34)
    for idx, (ttl, cmap) in enumerate([
        ("Phase Aberration Across Layers", "Blues"),
        ("Pulsatile Shear Drag Escape", "OrRd"),
        ("Tx/Rx Same-Aperture Interference", "Purples"),
    ], 1):
        fig, ax = plt.subplots(figsize=(4.3, 3.2))
        _sci_ax(ax, "Normalized Time / Space", "Amplitude / Field", ttl)
        t = np.linspace(0, 6.28, 200)
        if idx == 1:
            F = np.exp(-((X - 0.55)**2 + (Y + 0.35)**2) / 0.35) + 0.75 * np.exp(-((X + 0.65)**2 + (Y - 0.3)**2) / 0.4)
            ax.contourf(X, Y, F, levels=14, cmap=cmap)
        elif idx == 2:
            ax.plot(t, 15 + 7 * np.sin(2 * t) ** 2, color=ACC, lw=2.3, label="Pulsatile Drag")
            ax.axhline(14.0, color=PRI, ls="--", lw=1.8, label="Static Trap Limit")
            ax.legend(frameon=False, fontsize=9.5)
        else:
            ax.plot(t, np.sin(8 * t) * np.exp(-0.25 * t), color=PRI, lw=1.8, label="Tx Burst")
            ax.plot(t, 0.18 * np.sin(22 * t + 0.6), color=ACC, lw=1.5, label="Weak Echo")
            ax.legend(frameon=False, fontsize=9.5)
        _save(fig, os.path.join(out_dir, f"rq_ch{idx}.png"))

    # 5. venn_soft.png (ar ~ 1.21, strictly borderless translucent circles!)
    fig, ax = plt.subplots(figsize=(4.8, 3.95))
    ax.set_facecolor("#FFFFFF")
    ax.axis("off")
    centers = [(-0.62, 0.38, PRI, "Wavefield\nPhysics"), (0.62, 0.38, TEAL, "Fluid-Solid\nMechanics"), (0.0, -0.58, ACC, "Closed-Loop\nControl")]
    for cx, cy, col, lbl in centers:
        ax.add_patch(Circle((cx, cy), 1.05, facecolor=col, edgecolor="none", alpha=0.22))
        ax.text(cx * 1.38, cy * 1.38, lbl, ha="center", va="center", fontsize=12.5, fontweight="bold", color=INK)
    ax.text(0, 0.06, "RQ1-RQ3\nCoupled Core", ha="center", va="center", fontsize=12, fontweight="bold", color=ACC)
    ax.set_xlim(-2.05, 2.05)
    ax.set_ylim(-1.85, 1.75)
    _save(fig, os.path.join(out_dir, "venn_soft.png"))

    # 6. meth_struct_cad.png & mpc_wide.png & meth_hologram_wide.png (wide slots in METH-01)
    def _draw_block_chain(path, labels, aspect_w=6.4, aspect_h=1.85):
        fig, ax = plt.subplots(figsize=(aspect_w, aspect_h))
        ax.set_facecolor("#FFFFFF")
        ax.axis("off")
        xs = np.linspace(0.06, 0.74, len(labels))
        for i, (lx, txt) in enumerate(zip(xs, labels)):
            col = PRI if i < len(labels) - 1 else ACC
            ax.add_patch(FancyBboxPatch((lx, 0.22), 0.20, 0.56, boxstyle="round,pad=0.03", facecolor="#FFFFFF", edgecolor=col, linewidth=1.8))
            ax.text(lx + 0.10, 0.50, txt, ha="center", va="center", fontsize=10.5, fontweight="bold", color=INK)
            if i < len(labels) - 1:
                ax.add_patch(FancyArrowPatch((lx + 0.215, 0.50), (xs[i + 1] - 0.015, 0.50), arrowstyle="->", mutation_scale=14, lw=1.8, color=PRI))
        ax.set_xlim(0, 1)
        ax.set_ylim(0, 1)
        _save(fig, path)

    _draw_block_chain(os.path.join(out_dir, "meth_struct_cad.png"),
                      ["2D Piezo\n64x64 Array", "Matching\nAcoustic Lens", "256-Ch FPGA\nPhase Driver", "Focused\nVortex Beam"], 6.4, 1.82)
    _draw_block_chain(os.path.join(out_dir, "mpc_wide.png"),
                      ["Interleaved\nDoppler Rx", "Phase & Flow\nEstimator", "PINN Inverse\nSolver", "Thermal-Safe\nMPC Law"], 6.6, 1.76)
    _draw_block_chain(os.path.join(out_dir, "mpc_clean.png"),
                      ["Echo\nSensing", "State\nEst.", "MPC\nSolver"], 4.2, 3.15)

    # 7. meth_hologram_sq.png (ar ~ 1.30), meth_hologram_sim.png (ar ~ 2.15) & meth_hologram_wide.png (ar ~ 3.9)
    fig_sq, ax_sq = plt.subplots(figsize=(4.0, 3.1))
    _sci_ax(ax_sq, "x (mm)", "y (mm)", "Twin-Vortex Field")
    ax_sq.contourf(X, Y, (R**2) * np.exp(-R**2 / 0.52), levels=15, cmap="Blues")
    _save(fig_sq, os.path.join(out_dir, "meth_hologram_sq.png"))

    for fn, fw, fh in [("meth_hologram_sim.png", 5.2, 2.42), ("meth_hologram_wide.png", 6.4, 1.65)]:
        fig, (a1, a2) = plt.subplots(1, 2, figsize=(fw, fh))
        V1 = (R**2) * np.exp(-R**2 / 0.52)
        V2 = np.sin(2 * TH - 1.8 * R)
        _sci_ax(a1, "x (mm)", "y (mm)", "Twin-Vortex Amplitude")
        a1.contourf(X, Y, V1, levels=15, cmap="Blues")
        _sci_ax(a2, "x (mm)", "", "Optimized Phase Map")
        a2.contourf(X, Y, V2, levels=15, cmap="twilight")
        fig.tight_layout(pad=0.5)
        _save(fig, os.path.join(out_dir, fn))

    # 8. eq_dynamics.png (pure white borderless serif equation, ar ~ 8.2)
    fig, ax = plt.subplots(figsize=(6.6, 0.80))
    ax.set_facecolor("#FFFFFF")
    ax.axis("off")
    ax.text(0.46, 0.50,
            r"$\min_{\mathbf{\phi}_k}\ \sum_{j=1}^{H} \|\hat{\mathbf{p}}_{k+j} - \mathbf{p}_{\mathrm{ref}}\|_Q^2 + \|\Delta \mathbf{\phi}_k\|_R^2"
            r"\quad \mathrm{s.t.}\ T_{\max} \leq 41.5\,^\circ\mathrm{C}$",
            ha="center", va="center", fontsize=14.5, color=INK)
    ax.text(0.97, 0.50, "(1)", ha="right", va="center", fontsize=13.5, fontweight="bold", color=INK)
    _save(fig, os.path.join(out_dir, "eq_dynamics.png"))

    # 9. res_hardware_bench.png (ar ~ 1.38)
    fig, ax = plt.subplots(figsize=(4.8, 3.45))
    _sci_ax(ax, "Frequency (MHz)", "Transmit Efficiency (%)", "Prototype Transducer Array Calibration")
    f = np.linspace(1.2, 3.2, 120)
    ax.plot(f, 84.5 * np.exp(-((f - 2.2) / 0.45) ** 2), color=PRI, lw=2.5, label="Measured Array (Ours)")
    ax.plot(f, 61.0 * np.exp(-((f - 2.15) / 0.35) ** 2), color=GRAY, ls="--", lw=1.8, label="Commercial Baseline")
    ax.axvline(2.2, color=ACC, ls=":", lw=1.5)
    ax.legend(frameon=False, fontsize=9.5, loc="upper right")
    _save(fig, os.path.join(out_dir, "res_hardware_bench.png"))

    # 10. res_seq_base.png & res_seq_ours.png (4-frame horizontal time-sequence strip, ar ~ 4.8)
    for fn, is_ours in [("res_seq_base.png", False), ("res_seq_ours.png", True)]:
        fig, axes = plt.subplots(1, 4, figsize=(6.8, 1.42))
        times = ["t = 0.0 s", "t = 2.0 s", "t = 5.0 s", "t = 10.0 s"]
        drifts = [0.0, 0.45, 1.35, 1.95] if not is_ours else [0.0, 0.05, -0.04, 0.03]
        for ax, tm, dx in zip(axes, times, drifts):
            _sci_ax(ax)
            ax.set_xticks([])
            ax.set_yticks([])
            ax.contourf(X, Y, np.exp(-R**2 / 0.7), levels=10, cmap="Blues", alpha=0.55)
            ax.add_patch(Circle((0, 0), 0.38, fill=False, edgecolor=PRI, ls="--", lw=1.3))
            ax.scatter([dx], [0.1 * dx], color=ACC if is_ours else GRAY, edgecolor=INK, s=90, zorder=6)
            ax.set_title(tm, fontsize=10, fontweight="bold", pad=3)
            ax.set_xlim(-2.1, 2.1)
            ax.set_ylim(-1.5, 1.5)
        fig.tight_layout(pad=0.35)
        _save(fig, os.path.join(out_dir, fn))

    # 11. res_tracking_curve.png (ar ~ 2.06)
    fig, ax = plt.subplots(figsize=(5.4, 2.62))
    _sci_ax(ax, "Time (s)", "3D Tracking Error (um)")
    t = np.linspace(0, 10, 220)
    err_open = 35 + 185 * (1 - np.exp(-0.45 * t)) + 18 * np.sin(3.2 * t)
    err_ours = 11.8 + 3.2 * np.sin(3.2 * t) * np.exp(-0.15 * t)
    ax.plot(t, err_open, color=GRAY, ls="--", lw=2.0, label="Open-Loop Focus (>210 um)")
    ax.plot(t, err_ours, color=ACC, lw=2.4, label="Closed-Loop Twin-Vortex (11.8 um)")
    ax.fill_between(t, err_ours - 2.4, err_ours + 2.4, color=ACC, alpha=0.18)
    ax.legend(frameon=False, fontsize=9.5, loc="center right")
    _save(fig, os.path.join(out_dir, "res_tracking_curve.png"))

    # 12. res_grid_curves.png (2x2 evaluation grid, ar ~ 1.28)
    fig, axes = plt.subplots(2, 2, figsize=(5.8, 4.5))
    t_s = np.linspace(5, 25, 40)
    _sci_ax(axes[0, 0], "Flow (cm/s)", "Retention (%)", "(a) Flow Robustness")
    axes[0, 0].plot(t_s, 98 - 0.35 * (t_s - 5) ** 1.3, color=ACC, lw=2.2, label="Ours")
    axes[0, 0].plot(t_s, np.maximum(8, 92 - 4.2 * (t_s - 5)), color=GRAY, ls="--", lw=1.8, label="Open")
    axes[0, 0].legend(frameon=False, fontsize=8.5)

    _sci_ax(axes[0, 1], "Depth (mm)", "PSNR (dB)", "(b) Penetration Depth")
    d = np.array([20, 35, 50, 65])
    axes[0, 1].plot(d, [29.1, 27.8, 26.4, 24.9], "o-", color=PRI, lw=2.1)
    axes[0, 1].plot(d, [21.0, 17.5, 14.2, 11.8], "s--", color=GRAY, lw=1.7)

    _sci_ax(axes[1, 0], "Variant", "Capture (%)", "(c) Module Ablation")
    axes[1, 0].bar(["Full", "-Phase", "-FF", "Open"], [93.0, 68.4, 65.2, 34.2], color=[ACC, PRI, PRI, GRAY], width=0.55)

    _sci_ax(axes[1, 1], "Time (min)", "Temp (C)", "(d) Thermal Safety")
    tm = np.linspace(0, 10, 80)
    axes[1, 1].plot(tm, 37.0 + 4.3 * (1 - np.exp(-0.6 * tm)), color=TEAL, lw=2.2)
    axes[1, 1].axhline(42.0, color=ACC, ls="--", lw=1.4)
    fig.tight_layout(pad=0.65)
    _save(fig, os.path.join(out_dir, "res_grid_curves.png"))

    # 13. res_vivo_matrix.png (2x3 controlled phantom/in-vivo matrix, ar ~ 1.38)
    fig, axes = plt.subplots(2, 3, figsize=(5.8, 4.2))
    titles = ["Control (t=0s)", "Open-Loop (t=60s)", "Closed-Loop (t=60s)",
              "Thermal Map (Ctrl)", "Thermal Map (Open)", "Thermal Map (Ours)"]
    for i, (ax, ttl) in enumerate(zip(axes.flat, titles)):
        _sci_ax(ax, title=ttl)
        ax.set_xticks([])
        ax.set_yticks([])
        if i < 3:
            spread = [0.9, 1.35, 0.28][i]
            ax.contourf(X, Y, np.exp(-(X**2 + Y**2) / spread), levels=12, cmap="Blues")
        else:
            t_pk = [0.2, 0.95, 0.45][i - 3]
            ax.contourf(X, Y, t_pk * np.exp(-(X**2 + Y**2) / 0.8), levels=12, cmap="YlOrRd", vmin=0, vmax=1.0)
    fig.tight_layout(pad=0.55)
    _save(fig, os.path.join(out_dir, "res_vivo_matrix.png"))

    return out_dir


if __name__ == "__main__":
    import sys
    target = sys.argv[1] if len(sys.argv) > 1 else os.path.join(tempfile.gettempdir(), "academic_ppt_demo_figs")
    print("Generated demo figures in:", ensure_demo_figures(target))
