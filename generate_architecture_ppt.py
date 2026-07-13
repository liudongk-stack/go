#!/usr/bin/env python3
"""Generate AI Native 作业平台架构图 PPT from specification."""

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.oxml.ns import qn
from pptx.oxml import parse_xml

# Color palette
DARK_BLUE = RGBColor(0, 32, 96)       # #002060
TEAL = RGBColor(0, 139, 139)          # #008B8B
LIGHT_BLUE_FILL = RGBColor(230, 242, 255)
LIGHT_BLUE_LINE = RGBColor(100, 149, 237)
WHITE = RGBColor(255, 255, 255)
BLACK = RGBColor(0, 0, 0)
DARK_GRAY = RGBColor(51, 51, 51)
MID_GRAY = RGBColor(102, 102, 102)


def set_shape_fill(shape, color, transparency=0):
    fill = shape.fill
    fill.solid()
    fill.fore_color.rgb = color


def set_shape_line(shape, color, width_pt=1.0, dash=None):
    line = shape.line
    line.color.rgb = color
    line.width = Pt(width_pt)
    if dash:
        line.dash_style = dash


def add_textbox(slide, left, top, width, height, text, font_size=9,
                bold=False, color=DARK_GRAY, align=PP_ALIGN.LEFT,
                font_name="Microsoft YaHei", anchor=MSO_ANCHOR.TOP):
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = True
    tf.auto_size = None
    tf.vertical_anchor = anchor
    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(font_size)
    p.font.bold = bold
    p.font.color.rgb = color
    p.font.name = font_name
    p.alignment = align
    return txBox


def add_multiline_textbox(slide, left, top, width, height, lines,
                          font_size=8, color=DARK_GRAY, bold_first=False,
                          align=PP_ALIGN.LEFT, line_spacing=1.0):
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = True
    tf.auto_size = None
    for i, line_info in enumerate(lines):
        if i == 0:
            p = tf.paragraphs[0]
        else:
            p = tf.add_paragraph()
        if isinstance(line_info, tuple):
            text, fs, b, c = line_info
            p.text = text
            p.font.size = Pt(fs)
            p.font.bold = b
            p.font.color.rgb = c
        else:
            p.text = line_info
            p.font.size = Pt(font_size)
            p.font.bold = (bold_first and i == 0)
            p.font.color.rgb = color
        p.font.name = "Microsoft YaHei"
        p.alignment = align
        p.space_after = Pt(2)
    return txBox


def add_rounded_rect(slide, left, top, width, height, fill_color, line_color,
                     line_width=1.5, dash=None):
    shape = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height
    )
    set_shape_fill(shape, fill_color)
    set_shape_line(shape, line_color, line_width, dash)
    shape.adjustments[0] = 0.05
    return shape


def add_rect(slide, left, top, width, height, fill_color, line_color,
             line_width=1.5, dash=None):
    shape = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, left, top, width, height
    )
    set_shape_fill(shape, fill_color)
    set_shape_line(shape, line_color, line_width, dash)
    return shape


def add_arrow_line(slide, x1, y1, x2, y2, color, width_pt=1.5, dashed=False):
    """Add connector with arrow head."""
    connector = slide.shapes.add_connector(
        MSO_CONNECTOR.STRAIGHT, x1, y1, x2, y2
    )
    connector.line.color.rgb = color
    connector.line.width = Pt(width_pt)
    if dashed:
        connector.line.dash_style = 4  # dash
    # Add arrow at end
    ln = connector.line._ln
    tail = parse_xml(
        '<a:tailEnd xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        'type="triangle" w="med" len="med"/>'
    )
    ln.append(tail)
    return connector


def add_labeled_arrow(slide, x1, y1, x2, y2, label, color, width_pt=1.5,
                      dashed=False, label_offset=(0, 0), font_size=7,
                      bold_label=False):
    add_arrow_line(slide, x1, y1, x2, y2, color, width_pt, dashed)
    mx = (x1 + x2) / 2 + label_offset[0]
    my = (y1 + y2) / 2 + label_offset[1]
    lw = Inches(1.2)
    lh = Inches(0.25)
    add_textbox(slide, mx - lw / 2, my - lh / 2, lw, lh, label,
                font_size=font_size, bold=bold_label, color=color,
                align=PP_ALIGN.CENTER)


def add_banner(slide, left, top, width, height, text, bg_color=DARK_BLUE,
               font_size=8):
    banner = add_rect(slide, left, top, width, height, bg_color, bg_color)
    add_textbox(slide, left + Inches(0.1), top + Inches(0.03),
                width - Inches(0.2), height - Inches(0.06),
                text, font_size=font_size, bold=False, color=WHITE,
                align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    return banner


def build_presentation():
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)

    blank_layout = prs.slide_layouts[6]
    slide = prs.slides.add_slide(blank_layout)

    # ── Title ──
    add_textbox(slide, Inches(1.5), Inches(0.15), Inches(10.3), Inches(0.45),
                "AI Native 作业平台简要架构图", font_size=22, bold=True,
                color=DARK_BLUE, align=PP_ALIGN.CENTER)

    add_textbox(
        slide, Inches(0.8), Inches(0.58), Inches(11.7), Inches(0.38),
        "CloudReq / CodeHub 提供最小事实源，Multica 作为 AI Native 作业中心，"
        "负责作业对象、触发方式、能力编排与任务执行闭环，CodeAgent 负责执行，EShow 负责经营观测。",
        font_size=9, color=MID_GRAY, align=PP_ALIGN.CENTER
    )

    # ── 超级团队 (Top Left) ──
    st_left = Inches(0.35)
    st_top = Inches(1.05)
    st_w = Inches(1.35)
    st_h = Inches(0.75)

    st_box = add_rounded_rect(slide, st_left, st_top, st_w, st_h,
                              RGBColor(245, 248, 252), DARK_BLUE, 1.5)
    add_textbox(slide, st_left, st_top + Inches(0.08), st_w, Inches(0.3),
                "★  超级团队", font_size=10, bold=True, color=DARK_BLUE,
                align=PP_ALIGN.CENTER)
    add_textbox(slide, st_left, st_top + Inches(0.38), st_w, Inches(0.25),
                "Super Team", font_size=7, color=MID_GRAY,
                align=PP_ALIGN.CENTER)

    # Arrow: 超级团队 → Multica (主要作业入口)
    add_labeled_arrow(
        slide,
        st_left + st_w, st_top + st_h / 2,
        Inches(3.15), Inches(1.45),
        "主要作业入口", DARK_BLUE, width_pt=2.0, bold_label=True,
        label_offset=(Inches(0.15), Inches(-0.18)), font_size=8
    )

    # ── CloudReq (Left Top) ──
    cr_left = Inches(0.35)
    cr_top = Inches(1.95)
    cr_w = Inches(2.35)
    cr_h = Inches(1.55)

    add_rounded_rect(slide, cr_left, cr_top, cr_w, cr_h,
                     LIGHT_BLUE_FILL, LIGHT_BLUE_LINE, 1.5)
    add_textbox(slide, cr_left + Inches(0.1), cr_top + Inches(0.08),
                cr_w - Inches(0.2), Inches(0.28),
                "CloudReq", font_size=13, bold=True, color=DARK_BLUE,
                align=PP_ALIGN.CENTER)
    add_textbox(slide, cr_left + Inches(0.1), cr_top + Inches(0.35),
                cr_w - Inches(0.2), Inches(0.22),
                "最小需求事实源", font_size=8, color=MID_GRAY,
                align=PP_ALIGN.CENTER)
    add_multiline_textbox(
        slide, cr_left + Inches(0.15), cr_top + Inches(0.6),
        cr_w - Inches(0.3), Inches(0.85),
        [
            "• 需求 / 版本 / 迭代",
            "• 原始 Issue",
            "• 必要状态回写",
        ],
        font_size=8, color=DARK_GRAY
    )

    # ── CodeHub (Left Bottom) ──
    ch_left = Inches(0.35)
    ch_top = Inches(3.7)
    ch_w = Inches(2.35)
    ch_h = Inches(1.25)

    add_rounded_rect(slide, ch_left, ch_top, ch_w, ch_h,
                     LIGHT_BLUE_FILL, LIGHT_BLUE_LINE, 1.5)
    add_textbox(slide, ch_left + Inches(0.1), ch_top + Inches(0.08),
                ch_w - Inches(0.2), Inches(0.28),
                "CodeHub", font_size=13, bold=True, color=DARK_BLUE,
                align=PP_ALIGN.CENTER)
    add_textbox(slide, ch_left + Inches(0.1), ch_top + Inches(0.35),
                ch_w - Inches(0.2), Inches(0.22),
                "最小代码事实源", font_size=8, color=MID_GRAY,
                align=PP_ALIGN.CENTER)
    add_multiline_textbox(
        slide, ch_left + Inches(0.15), ch_top + Inches(0.58),
        ch_w - Inches(0.3), Inches(0.55),
        [
            "• Repo / Branch",
            "• Commit / PR / Merge",
        ],
        font_size=8, color=DARK_GRAY
    )

    # ── Multica (Center Core) ──
    mc_left = Inches(3.1)
    mc_top = Inches(1.15)
    mc_w = Inches(5.85)
    mc_h = Inches(4.15)

    # Double border effect
    outer = add_rect(slide, mc_left - Inches(0.04), mc_top - Inches(0.04),
                     mc_w + Inches(0.08), mc_h + Inches(0.08),
                     WHITE, DARK_BLUE, 2.5)
    mc_box = add_rect(slide, mc_left, mc_top, mc_w, mc_h,
                      RGBColor(240, 245, 252), DARK_BLUE, 2.0)

    add_textbox(slide, mc_left + Inches(0.15), mc_top + Inches(0.08),
                Inches(2.5), Inches(0.32),
                "Multica", font_size=16, bold=True, color=DARK_BLUE)
    add_textbox(slide, mc_left + Inches(0.15), mc_top + Inches(0.38),
                Inches(3.0), Inches(0.22),
                "AI Native 作业中心", font_size=9, color=MID_GRAY)
    add_textbox(slide, mc_left + mc_w - Inches(2.8), mc_top + Inches(0.1),
                Inches(2.6), Inches(0.25),
                "Assign / @Mention / Chat / Autopilot",
                font_size=7, color=DARK_BLUE, align=PP_ALIGN.RIGHT)

    # Internal columns A-E
    col_top = mc_top + Inches(0.68)
    col_h = Inches(2.55)
    col_w = Inches(1.05)
    col_gap = Inches(0.08)
    cols_data = [
        ("A. 作业对象", "📄", [
            "Issue / Project",
            "",
            "核心工作单元，",
            "可分配给人或 Agent",
        ]),
        ("B. 触发方式", "⚡", [
            "Assign",
            "@Mention",
            "Chat",
            "Autopilot",
            "",
            "4 种触发路径",
        ]),
        ("C. 组织与能力", "👥", [
            "Agent 配置",
            "Skills 管理",
            "Squads 编排",
            "",
            "专家能力沉淀 +",
            "小队路由",
        ]),
        ("D. 执行编排", "📋", [
            "Task Queue",
            "Context Builder",
            "Task 状态机",
            "评论协作 / 状态推进",
            "",
            "任务入队、调度、",
            "回写闭环",
        ]),
        ("E. 运行架构", "🖥", [
            "Server",
            "Daemon",
            "AI Coding Tools",
            "",
            "Server 不执行 AI；",
            "Daemon 在本机驱动",
            "本地工具",
        ]),
    ]

    for i, (title, icon, items) in enumerate(cols_data):
        cx = mc_left + Inches(0.12) + i * (col_w + col_gap)
        col_box = add_rounded_rect(
            slide, cx, col_top, col_w, col_h,
            WHITE, RGBColor(180, 200, 230), 1.0
        )
        add_textbox(slide, cx + Inches(0.03), col_top + Inches(0.05),
                    col_w - Inches(0.06), Inches(0.22),
                    f"{icon} {title}", font_size=7, bold=True, color=DARK_BLUE,
                    align=PP_ALIGN.CENTER)
        lines = []
        for item in items:
            if item == "":
                lines.append("")
            else:
                lines.append(item)
        add_multiline_textbox(
            slide, cx + Inches(0.04), col_top + Inches(0.3),
            col_w - Inches(0.08), col_h - Inches(0.35),
            lines, font_size=6.5, color=DARK_GRAY, align=PP_ALIGN.LEFT
        )

    # Multica bottom banner
    banner_top = mc_top + mc_h - Inches(0.52)
    add_banner(
        slide, mc_left + Inches(0.1), banner_top,
        mc_w - Inches(0.2), Inches(0.38),
        "★ Multica 的核心：把 Agent 从聊天工具升级为可分配、可协作、可追踪的作业成员",
        bg_color=DARK_BLUE, font_size=7.5
    )

    # ── CodeAgent (Right) ──
    ca_left = Inches(9.35)
    ca_top = Inches(1.55)
    ca_w = Inches(2.15)
    ca_h = Inches(3.05)

    add_rounded_rect(slide, ca_left, ca_top, ca_w, ca_h,
                     RGBColor(230, 248, 248), TEAL, 2.0)
    add_textbox(slide, ca_left + Inches(0.1), ca_top + Inches(0.1),
                ca_w - Inches(0.2), Inches(0.3),
                "CodeAgent", font_size=14, bold=True, color=TEAL,
                align=PP_ALIGN.CENTER)
    add_textbox(slide, ca_left + Inches(0.1), ca_top + Inches(0.38),
                ca_w - Inches(0.2), Inches(0.22),
                "本地执行面", font_size=8, color=MID_GRAY,
                align=PP_ALIGN.CENTER)

    ca_items = [
        "↓ 拉取任务",
        "📄 读取上下文",
        "🔧 调用 AI Coding Tool",
        "</> 修改代码 / 运行测试",
        "☁ 回传日志 / 结果",
    ]
    add_multiline_textbox(
        slide, ca_left + Inches(0.15), ca_top + Inches(0.65),
        ca_w - Inches(0.3), ca_h - Inches(0.75),
        ca_items, font_size=8, color=DARK_GRAY
    )

    # ── EShow (Bottom Center) ──
    es_left = Inches(3.35)
    es_top = Inches(5.55)
    es_w = Inches(6.55)
    es_h = Inches(1.35)

    add_rounded_rect(slide, es_left, es_top, es_w, es_h,
                     RGBColor(230, 248, 248), TEAL, 2.0)
    add_textbox(slide, es_left + Inches(0.15), es_top + Inches(0.06),
                Inches(2.5), Inches(0.28),
                "EShow", font_size=13, bold=True, color=TEAL)
    add_textbox(slide, es_left + Inches(0.15), es_top + Inches(0.32),
                Inches(3.0), Inches(0.2),
                "AI 作业经营看板", font_size=8, color=MID_GRAY)

    # 2x3 metrics grid
    metrics = [
        ("📊", "Token 消耗"),
        ("👥", "Subagent 使用"),
        ("▦", "Issue 全景"),
        ("💡", "Skill 使用"),
        ("⏱", "Agent 效能"),
        ("📈", "代码变化 / 成功率 / 返工率"),
    ]
    grid_left = es_left + Inches(0.15)
    grid_top = es_top + Inches(0.55)
    cell_w = Inches(2.0)
    cell_h = Inches(0.32)
    for idx, (icon, label) in enumerate(metrics):
        row = idx // 3
        col = idx % 3
        cx = grid_left + col * cell_w
        cy = grid_top + row * cell_h
        add_textbox(slide, cx, cy, cell_w, cell_h,
                    f"{icon}  {label}", font_size=7, color=DARK_GRAY)

    # ── Arrows / Connections ──

    # CloudReq → Multica (dotted)
    add_labeled_arrow(
        slide,
        cr_left + cr_w, cr_top + Inches(0.5),
        mc_left, mc_top + Inches(0.5),
        "同步需求 / 版本 / 迭代 / Issue ID",
        LIGHT_BLUE_LINE, width_pt=1.2, dashed=True,
        label_offset=(Inches(0.0), Inches(-0.15)), font_size=6.5
    )

    # Multica → CloudReq (dotted, return)
    add_labeled_arrow(
        slide,
        mc_left, mc_top + Inches(0.85),
        cr_left + cr_w, cr_top + Inches(0.95),
        "必要状态回写 / 结果摘要",
        LIGHT_BLUE_LINE, width_pt=1.2, dashed=True,
        label_offset=(Inches(0.0), Inches(0.12)), font_size=6.5
    )

    # CodeHub → Multica (dotted)
    add_labeled_arrow(
        slide,
        ch_left + ch_w, ch_top + Inches(0.35),
        mc_left, mc_top + mc_h - Inches(1.0),
        "代码事实 / PR 状态 / Merge 结果",
        LIGHT_BLUE_LINE, width_pt=1.2, dashed=True,
        label_offset=(Inches(0.0), Inches(0.1)), font_size=6.5
    )

    # CodeHub → CodeAgent (thin teal)
    add_labeled_arrow(
        slide,
        ch_left + ch_w, ch_top + Inches(0.1),
        ca_left, ca_top + ca_h - Inches(0.3),
        "Clone / Branch / Commit / PR",
        TEAL, width_pt=1.0,
        label_offset=(Inches(0.3), Inches(0.0)), font_size=6.5
    )

    # CloudReq → EShow (dotted)
    add_labeled_arrow(
        slide,
        cr_left + Inches(0.5), cr_top + cr_h,
        es_left, es_top,
        "版本 / 迭代 / 原始 Issue 维度",
        LIGHT_BLUE_LINE, width_pt=1.0, dashed=True,
        label_offset=(Inches(-0.3), Inches(-0.12)), font_size=6
    )

    # CodeHub → EShow (dotted)
    add_labeled_arrow(
        slide,
        ch_left + ch_w - Inches(0.3), ch_top + ch_h,
        es_left + Inches(0.5), es_top,
        "代码量 / PR / Commit / Merge",
        LIGHT_BLUE_LINE, width_pt=1.0, dashed=True,
        label_offset=(Inches(0.0), Inches(-0.1)), font_size=6
    )

    # Multica → CodeAgent (solid blue)
    add_labeled_arrow(
        slide,
        mc_left + mc_w, mc_top + Inches(1.5),
        ca_left, ca_top + Inches(0.8),
        "Task / Context / Skills / Squad Plan",
        DARK_BLUE, width_pt=2.0,
        label_offset=(Inches(0.0), Inches(-0.15)), font_size=7
    )

    # CodeAgent → Multica (solid teal)
    add_labeled_arrow(
        slide,
        ca_left, ca_top + Inches(1.5),
        mc_left + mc_w, mc_top + Inches(2.2),
        "执行日志 / 结果 / 阻塞 / Token",
        TEAL, width_pt=2.0,
        label_offset=(Inches(0.0), Inches(0.12)), font_size=7
    )

    # Multica → EShow (thick blue, bold label)
    add_labeled_arrow(
        slide,
        mc_left + mc_w / 2, mc_top + mc_h,
        es_left + es_w / 2, es_top,
        "AI 作业主数据", DARK_BLUE, width_pt=3.0, bold_label=True,
        label_offset=(Inches(0.5), Inches(-0.05)), font_size=9
    )

    # CodeAgent → EShow (dotted teal)
    add_labeled_arrow(
        slide,
        ca_left + ca_w / 2, ca_top + ca_h,
        es_left + es_w - Inches(0.8), es_top,
        "执行明细", TEAL, width_pt=1.0, dashed=True,
        label_offset=(Inches(0.2), Inches(-0.08)), font_size=7
    )

    # EShow → Right (cost/efficiency insight)
    add_labeled_arrow(
        slide,
        es_left + es_w, es_top + es_h / 2,
        Inches(12.8), es_top + es_h / 2,
        "成本 / 效能 / 质量洞察", TEAL, width_pt=2.0, bold_label=True,
        label_offset=(Inches(0.0), Inches(-0.18)), font_size=8
    )

    # ── Footer Banner ──
    footer_top = Inches(7.0)
    add_banner(
        slide, Inches(0.2), footer_top,
        Inches(12.9), Inches(0.38),
        "🛡 职责边界：CloudReq 管需求事实，CodeHub 管代码事实，"
        "Multica 管 AI 作业，CodeAgent 管执行，EShow 管度量与复盘。",
        bg_color=DARK_BLUE, font_size=8.5
    )

    return prs


if __name__ == "__main__":
    output_path = "/workspace/AI_Native_作业平台简要架构图.pptx"
    prs = build_presentation()
    prs.save(output_path)
    print(f"PPT saved to: {output_path}")
