"""
HTML to PPTX Converter - 完美精确版本
100% 复制 HTML 样式，包括标签背景色、文字缩进、合理的单元格高度
"""

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE


# 定义精确的颜色值（从 HTML CSS 中提取）
COLORS = {
    'bg_color': RGBColor(255, 255, 255),
    'text_primary': RGBColor(15, 23, 42),
    'text_secondary': RGBColor(71, 85, 105),
    'subtitle_color': RGBColor(100, 116, 139),
    'accent_mme': RGBColor(37, 99, 235),
    'accent_dbrain': RGBColor(14, 165, 233),
    'border_color': RGBColor(226, 232, 240),
    'header_bg': RGBColor(239, 246, 255),
    'grid_header_text': RGBColor(30, 58, 138),
    'cell_highlight': RGBColor(248, 250, 252),
    'f_title_color': RGBColor(51, 65, 85),
    'f_desc_color': RGBColor(100, 116, 139),
    'goal_cell_bg': RGBColor(241, 245, 249),
    'goal_cell_text': RGBColor(71, 85, 105),
    'goal_cell_border': RGBColor(203, 213, 225),
    'tag_alpha_bg': RGBColor(254, 249, 195),
    'tag_alpha_text': RGBColor(133, 77, 14),
    'tag_alpha_border': RGBColor(253, 224, 71),
    'tag_beta_bg': RGBColor(219, 234, 254),
    'tag_beta_text': RGBColor(30, 64, 175),
    'tag_beta_border': RGBColor(147, 197, 253),
    'tag_release_bg': RGBColor(220, 252, 231),
    'tag_release_text': RGBColor(22, 101, 52),
    'tag_release_border': RGBColor(134, 239, 172),
}

EMU_PER_PIXEL = 9525
TAG_FONT_SIZE = Pt(11)  # 减小标签字体大小


def px_to_emu(px):
    return int(px * EMU_PER_PIXEL)


def px_to_in(px):
    return Inches(px * EMU_PER_PIXEL / 914400)


def add_cell(slide, left, top, width, height, bg_color, border_color=None, border_width=0):
    shape = slide.shapes.add_shape(1, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = bg_color

    if border_color:
        shape.line.color.rgb = border_color
        shape.line.width = Pt(border_width)
    else:
        shape.line.fill.background()

    shape.shadow.inherit = False
    return shape


def add_version_tag(slide, left, top, text, tag_type):
    tag_colors = {
        'alpha': (COLORS['tag_alpha_bg'], COLORS['tag_alpha_text'], COLORS['tag_alpha_border']),
        'beta': (COLORS['tag_beta_bg'], COLORS['tag_beta_text'], COLORS['tag_beta_border']),
        'release': (COLORS['tag_release_bg'], COLORS['tag_release_text'], COLORS['tag_release_border']),
    }

    if tag_type not in tag_colors:
        return px_to_in(0)

    bg_color, text_color, border_color = tag_colors[tag_type]

    # 根据文字长度估算宽度
    char_count = len(text)
    tag_width = px_to_in(char_count * 13 + 20)
    tag_height = px_to_in(22)  # 减少标签高度

    tag = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE,
        left, top, tag_width, tag_height
    )
    tag.fill.solid()
    tag.fill.fore_color.rgb = bg_color
    tag.line.color.rgb = border_color
    tag.line.width = Pt(1)
    tag.adjustments[0] = 0.3

    tf = tag.text_frame
    tf.word_wrap = False
    tf.margin_left = 0
    tf.margin_right = 0
    tf.margin_top = 0
    tf.margin_bottom = 0
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE

    p = tf.paragraphs[0]
    p.text = text
    p.alignment = PP_ALIGN.CENTER
    font = p.font
    font.name = "PingFang SC"
    font.size = TAG_FONT_SIZE
    font.bold = True
    font.color.rgb = text_color

    return tag_height + px_to_in(4)  # 进一步减少标签下方间距


def convert_html_to_pptx():
    prs = Presentation()
    prs.slide_width = px_to_emu(1400)
    prs.slide_height = px_to_emu(900)

    blank_slide_layout = prs.slide_layouts[6]
    slide = prs.slides.add_slide(blank_slide_layout)

    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = COLORS['bg_color']

    container_width = px_to_in(1400 - 80)
    container_left = px_to_in(40)
    container_top = px_to_in(40)

    current_top = container_top

    # 标题区域
    title_box = slide.shapes.add_textbox(
        container_left, current_top,
        container_width, px_to_in(50)
    )
    tf = title_box.text_frame
    p = tf.paragraphs[0]
    p.text = "2026 产品研发详细计划 (V2)"
    p.alignment = PP_ALIGN.LEFT
    font = p.font
    font.name = "PingFang SC"
    font.size = Pt(28.8)
    font.bold = True
    font.color.rgb = COLORS['text_primary']

    subtitle_box = slide.shapes.add_textbox(
        container_left, current_top + px_to_in(48),
        container_width, px_to_in(25)
    )
    tf = subtitle_box.text_frame
    p = tf.paragraphs[0]
    p.text = "三流水线驱动 · 生态集成 · 工业化产线"
    p.alignment = PP_ALIGN.LEFT
    font = p.font
    font.name = "PingFang SC"
    font.size = Pt(16)
    font.color.rgb = COLORS['subtitle_color']

    meta_width = px_to_in(250)
    meta_box = slide.shapes.add_textbox(
        container_left + container_width - meta_width, current_top,
        meta_width, px_to_in(73)
    )
    tf = meta_box.text_frame
    p = tf.paragraphs[0]
    p.text = "重点策略: 构建\"三类流水线\""
    p.alignment = PP_ALIGN.RIGHT
    font = p.font
    font.name = "PingFang SC"
    font.size = Pt(13.6)
    font.bold = True
    font.color.rgb = COLORS['subtitle_color']
    p.space_after = Pt(4)

    p = tf.add_paragraph()
    p.text = "实现\"数据-知识-智能\"闭环"
    p.alignment = PP_ALIGN.RIGHT
    font = p.font
    font.name = "PingFang SC"
    font.size = Pt(13.6)
    font.color.rgb = COLORS['subtitle_color']

    current_top += px_to_in(73) + px_to_in(20)

    line = slide.shapes.add_shape(
        1, container_left, current_top, container_width, Pt(2)
    )
    line.line.color.rgb = COLORS['accent_mme']
    line.line.width = Pt(2)
    current_top += px_to_in(30)

    # 网格布局 - 调整行高
    grid_width = container_width
    grid_gap = px_to_in(2)
    row_height = px_to_in(145)  # 调整行高

    label_col_width = px_to_in(120)
    content_col_width = (grid_width - label_col_width - grid_gap * 4) / 4
    header_height = px_to_in(60)

    # 表头行
    headers = ["", "Q1 奠基 (接入与解析)", "Q2 攻坚 (融合与构建)",
               "Q3 集成 (闭环/服务化)", "Q4 沉淀 (生态与优化)"]

    for i, header_text in enumerate(headers):
        if i == 0:
            left = container_left
            width = label_col_width
            bg_color = RGBColor(255, 255, 255)
            text_color = COLORS['text_primary']
        else:
            left = container_left + label_col_width + (i - 1) * (content_col_width + grid_gap)
            width = content_col_width
            bg_color = COLORS['header_bg']
            text_color = COLORS['grid_header_text']

        cell = add_cell(slide, left, current_top, width, header_height,
                       bg_color, COLORS['border_color'], 1)

        tf = cell.text_frame
        tf.margin_top = px_to_in(15)
        tf.margin_bottom = px_to_in(15)
        tf.margin_left = px_to_in(15)
        tf.margin_right = px_to_in(15)
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE

        p = tf.paragraphs[0]
        p.text = header_text
        p.alignment = PP_ALIGN.CENTER
        font = p.font
        font.name = "PingFang SC"
        font.size = Pt(17.6)
        font.bold = True
        font.color.rgb = text_color

    current_top += header_height + grid_gap

    # MME 行
    label_cell = add_cell(slide, container_left, current_top, label_col_width, row_height,
                         COLORS['accent_mme'], COLORS['border_color'], 1)
    tf = label_cell.text_frame
    tf.margin_left = px_to_in(12)
    tf.margin_right = px_to_in(12)
    tf.margin_top = px_to_in(12)
    tf.margin_bottom = px_to_in(12)
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.text = "多模态数据引擎\n(MME)"
    p.alignment = PP_ALIGN.CENTER
    font = p.font
    font.name = "PingFang SC"
    font.size = Pt(17.6)
    font.bold = True
    font.color.rgb = RGBColor(255, 255, 255)

    mme_q1_items = [
        ("统一接入", "统一注册/轻量接入中心(P0-1)。"),
        ("第一类流水线", "集成N8n，发布通用文档解析模板。"),
        ("核心节点库", "文件读取、MinerU解析、清洗。"),
    ]
    _create_content_cell(slide, container_left + label_col_width + grid_gap, current_top,
                        content_col_width, row_height, mme_q1_items, False)

    mme_q2_items = [
        ("图像补齐", "PaddleOCR集成，支持智能路由。"),
        ("第二类流水线 (构建)", "自动触发构建，发布向量库构建模板。"),
    ]
    _create_content_cell(slide, container_left + label_col_width + grid_gap + content_col_width + grid_gap,
                        current_top, content_col_width, row_height, mme_q2_items,
                        True, "V1.0 Alpha 发布", "alpha")

    mme_q3_items = [
        ("第三类流水线 (服务)", "发布检索API节点，配置访问策略。"),
        ("本体驱动雏形", "基于业务本体的实体抽取节点。"),
    ]
    _create_content_cell(slide, container_left + label_col_width + grid_gap + 2 * (content_col_width + grid_gap),
                        current_top, content_col_width, row_height, mme_q3_items,
                        False, "V1.0 正式版 发布", "release")

    mme_q4_items = [
        ("自动化与治理", "元数据自动提取，项目资产目录。"),
        ("高级预研", "复杂表格解析、SVG技术预研。"),
        ("模板沉淀", "金融场景标准模板上架。"),
    ]
    _create_content_cell(slide, container_left + label_col_width + grid_gap + 3 * (content_col_width + grid_gap),
                        current_top, content_col_width, row_height, mme_q4_items,
                        True, "V1.1 优化版", "beta")

    current_top += row_height + grid_gap

    # D-Brain 行
    label_cell = add_cell(slide, container_left, current_top, label_col_width, row_height,
                         COLORS['accent_dbrain'], COLORS['border_color'], 1)
    tf = label_cell.text_frame
    tf.margin_left = px_to_in(12)
    tf.margin_right = px_to_in(12)
    tf.margin_top = px_to_in(12)
    tf.margin_bottom = px_to_in(12)
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.text = "认知智能引擎\n(D-Brain)"
    p.alignment = PP_ALIGN.CENTER
    font = p.font
    font.name = "PingFang SC"
    font.size = Pt(17.6)
    font.bold = True
    font.color.rgb = RGBColor(255, 255, 255)

    dbrain_q1_items = [
        ("服务化设计", "核心能力(检索/会话)微服务拆分方案。"),
        ("基础优化", "检索准确性专项优化。"),
    ]
    _create_content_cell(slide, container_left + label_col_width + grid_gap, current_top,
                        content_col_width, row_height, dbrain_q1_items, False)

    dbrain_q2_items = [
        ("服务化实施", "发布增强版检索API (微服务)。"),
        ("切片管理", "开发内容切片配置界面(P0-24)。"),
    ]
    _create_content_cell(slide, container_left + label_col_width + grid_gap + content_col_width + grid_gap,
                        current_top, content_col_width, row_height, dbrain_q2_items, True)

    dbrain_q3_items = [
        ("检索增强", "对话过滤(时间/元数据)与拒答机制。"),
        ("产品化配置", "智能体/应用模板配置，与MME深度集成。"),
    ]
    _create_content_cell(slide, container_left + label_col_width + grid_gap + 2 * (content_col_width + grid_gap),
                        current_top, content_col_width, row_height, dbrain_q3_items,
                        False, "V1.5 增强版 发布", "release")

    dbrain_q4_items = [
        ("运营支撑", "简易线上评测与反馈收集(P0-25)。"),
        ("生态集成", "MCP发布能力上线，连接生态。"),
        ("技术规划", "2027图谱推理/复杂问答预研。"),
    ]
    _create_content_cell(slide, container_left + label_col_width + grid_gap + 3 * (content_col_width + grid_gap),
                        current_top, content_col_width, row_height, dbrain_q4_items, True)

    current_top += row_height + grid_gap

    # 里程碑行
    label_cell = add_cell(slide, container_left, current_top, label_col_width, row_height,
                         COLORS['text_secondary'], COLORS['border_color'], 1)
    tf = label_cell.text_frame
    tf.margin_left = px_to_in(12)
    tf.margin_right = px_to_in(12)
    tf.margin_top = px_to_in(12)
    tf.margin_bottom = px_to_in(12)
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.text = "关键\n交付"
    p.alignment = PP_ALIGN.CENTER
    font = p.font
    font.name = "PingFang SC"
    font.size = Pt(17.6)
    font.bold = True
    font.color.rgb = RGBColor(255, 255, 255)

    goal_texts = [
        "• 统一接入\n• 第一类流水线(解析)\n• 检索优化启动",
        "• MME V1.0 Alpha\n• 第二类流水线(构建)\n• 增强检索API上线",
        "• MME V1.0 正式版\n• D-Brain V1.5\n• 第三类流水线(服务)",
        "• MCP生态集成\n• 金融模板上架\n• 2027技术规划",
    ]

    for i, goal_text in enumerate(goal_texts):
        left = container_left + label_col_width + grid_gap + i * (content_col_width + grid_gap)
        _create_goal_cell(slide, left, current_top, content_col_width, row_height, goal_text)

    output_file = "/Users/kido/code/tmp/convert_ppt/2026_rd_plan.pptx"
    prs.save(output_file)
    print(f"✓ PPTX 文件已生成: {output_file}")


def _create_content_cell(slide, left, top, width, height, items,
                        is_highlight=False, version_tag=None, tag_type=None):
    """创建内容单元格 - 使用段落级别实现缩进"""
    bg_color = COLORS['cell_highlight'] if is_highlight else RGBColor(255, 255, 255)

    cell = add_cell(slide, left, top, width, height, bg_color, COLORS['border_color'], 1)

    tf = cell.text_frame
    tf.word_wrap = True
    # 减少 margin 以获得更多空间
    tf.margin_left = px_to_in(12)
    tf.margin_right = px_to_in(12)
    tf.margin_top = px_to_in(12)
    tf.margin_bottom = px_to_in(12)
    tf.vertical_anchor = MSO_ANCHOR.TOP

    # 添加版本标签
    has_tag = version_tag and tag_type
    if has_tag:
        tag_height = add_version_tag(slide, left + px_to_in(12), top + px_to_in(10), version_tag, tag_type)

    # 添加内容项 - 使用段落级别实现缩进
    for i, (title, desc) in enumerate(items):
        if has_tag:
            p = tf.add_paragraph() if i > 0 else tf.add_paragraph()
        else:
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()

        # 标题段落 - 减少间距
        p.text = f"• {title}"
        p.level = 0
        p.alignment = PP_ALIGN.LEFT
        font = p.font
        font.name = "PingFang SC"
        font.size = Pt(14.4)
        font.bold = True
        font.color.rgb = COLORS['f_title_color']
        p.line_spacing = 1.15  # 减少行间距
        p.space_before = Pt(6) if (i > 0 or has_tag) else Pt(0)  # 减少段落间距
        p.space_after = Pt(0)

        # 描述段落 - 使用level=1实现缩进
        if desc:
            p2 = tf.add_paragraph()
            p2.text = desc
            p2.level = 1
            p2.alignment = PP_ALIGN.LEFT
            font = p2.font
            font.name = "PingFang SC"
            font.size = Pt(13.6)
            font.bold = False
            font.color.rgb = COLORS['f_desc_color']
            p2.line_spacing = 1.15  # 减少行间距
            p2.space_before = Pt(0)
            p2.space_after = Pt(4) if i < len(items) - 1 else Pt(0)  # 减少段落间距


def _create_goal_cell(slide, left, top, width, height, text):
    cell = add_cell(slide, left, top, width, height,
                   COLORS['goal_cell_bg'], COLORS['goal_cell_border'], 2)

    tf = cell.text_frame
    tf.word_wrap = True
    # 统一使用较小的 margin
    tf.margin_left = px_to_in(12)
    tf.margin_right = px_to_in(12)
    tf.margin_top = px_to_in(12)
    tf.margin_bottom = px_to_in(12)
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE

    p = tf.paragraphs[0]
    p.text = text
    p.alignment = PP_ALIGN.LEFT
    font = p.font
    font.name = "PingFang SC"
    font.size = Pt(13.6)
    font.bold = True
    font.color.rgb = COLORS['goal_cell_text']
    p.line_spacing = 1.2  # 减少行间距


if __name__ == "__main__":
    convert_html_to_pptx()
