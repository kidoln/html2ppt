"""
通用 CSS Grid 布局解析器
支持多种 grid 类型：rd-grid, matrix-grid, roadmap-grid, teams-grid, mechanisms-grid
"""
from bs4 import Tag
from typing import List, Optional, Tuple
import re

from html2pptx.models.grid import (
    FeatureItem, VersionTag, GridCell, GridLayout, GridType
)
from html2pptx.core import CSSParser, Color


class UniversalGridParser:
    """通用 CSS Grid 布局解析器"""

    def __init__(self, css_parser: CSSParser):
        self.css_parser = css_parser

    def parse_grid(self, element: Tag) -> GridLayout:
        """
        解析 CSS Grid 容器
        自动检测 grid 类型并使用相应的解析逻辑
        """
        # 1. 检测 grid 类型
        grid_type = self._detect_grid_type(element)

        # 2. 根据类型选择解析方法
        if grid_type == GridType.RD_GRID:
            return self._parse_rd_grid(element)
        elif grid_type == GridType.MATRIX_GRID:
            return self._parse_matrix_grid(element)
        elif grid_type == GridType.ROADMAP_GRID:
            return self._parse_roadmap_grid(element)
        elif grid_type == GridType.TEAMS_GRID:
            return self._parse_teams_grid(element)
        elif grid_type == GridType.MECHANISMS_GRID:
            return self._parse_mechanisms_grid(element)
        else:
            return self._parse_generic_grid(element)

    def _detect_grid_type(self, element: Tag) -> GridType:
        """检测 Grid 类型"""
        classes = element.get('class', [])

        if 'rd-grid' in classes:
            return GridType.RD_GRID
        elif 'matrix-grid' in classes:
            return GridType.MATRIX_GRID
        elif 'roadmap-grid' in classes:
            return GridType.ROADMAP_GRID
        elif 'teams-grid' in classes:
            return GridType.TEAMS_GRID
        elif 'mechanisms-grid' in classes:
            return GridType.MECHANISMS_GRID
        else:
            return GridType.GENERIC_GRID

    def _parse_grid_structure(self, element: Tag) -> Tuple[int, int, List[float]]:
        """解析 grid 基础结构：列数、行数、列宽"""
        styles = self.css_parser.get_styles_for_element(element)
        grid_template = styles.get('grid-template-columns', '')
        gap_str = styles.get('gap', '0px')

        # 解析 gap
        gap = self._parse_length(gap_str)

        # 解析列定义
        column_defs = []
        # 处理 grid-template-columns，可能有多种格式
        # 例如: "140px repeat(5, 1fr)" 或 "1fr 1fr 1fr" 或 "repeat(3, 1fr)"
        parts = self._split_grid_template(grid_template)
        for part in parts:
            part = part.strip()
            if not part:
                continue
            if part == '1fr':
                column_defs.append('1fr')
            elif part.endswith('fr') and part != '1fr':
                column_defs.append('1fr')
            elif part.endswith('px'):
                column_defs.append(self._parse_length(part))
            elif 'repeat' in part:
                # 解析 repeat(5, 1fr) 或 repeat(3, 1fr) 形式
                match = re.match(r'repeat\(\s*(\d+)\s*,\s*(\d+fr|1fr|auto)\s*\)', part)
                if match:
                    count = int(match.group(1))
                    for _ in range(count):
                        column_defs.append('1fr')

        columns = len(column_defs) if column_defs else 2

        # 计算行数
        children = [child for child in element.children if isinstance(child, Tag)]
        # 检查是否有明确的 grid-row 定义
        max_row = 0
        for child in children:
            style_str = child.get('style', '')
            row_match = re.search(r'grid-row:\s*(\d+)', style_str)
            if row_match:
                max_row = max(max_row, int(row_match.group(1)))

        if max_row > 0:
            rows = max_row
        else:
            rows = (len(children) + columns - 1) // columns

        return columns, rows, column_defs

    def _split_grid_template(self, template: str) -> List[str]:
        """分割 grid-template 值，正确处理 repeat() 中的逗号"""
        parts = []
        current = []
        paren_count = 0
        for char in template:
            if char == '(':
                paren_count += 1
                current.append(char)
            elif char == ')':
                paren_count -= 1
                current.append(char)
            elif char == ' ' and paren_count == 0:
                if current:
                    parts.append(''.join(current))
                    current = []
            else:
                current.append(char)
        if current:
            parts.append(''.join(current))
        return parts

    def _parse_length(self, value: str) -> float:
        """解析长度值"""
        value = value.strip()
        if value.endswith('px'):
            return float(value[:-2])
        elif value.endswith('rem'):
            return float(value[:-3]) * 16
        elif value.endswith('em'):
            return float(value[:-2]) * 16
        try:
            return float(value)
        except:
            return 0.0

    def _create_grid_cell(self, element: Tag, row: int, col: int) -> GridCell:
        """创建网格单元格并提取样式"""
        cell = GridCell(row=row, col=col, element=element)

        # 获取样式
        styles = self.css_parser.get_styles_for_element(element)
        classes = element.get('class', [])

        # 提取样式属性
        if 'background-color' in styles:
            cell.background_color = styles['background-color']
        if 'border-left-color' in styles:
            cell.border_left_color = styles['border-left-color']
        if 'border-left-width' in styles:
            cell.border_left_width = self._parse_length(styles['border-left-width'])
        if 'border-top-color' in styles:
            cell.border_top_color = styles['border-top-color']
        if 'border-top-width' in styles:
            cell.border_top_width = self._parse_length(styles['border-top-width'])
        if 'border-radius' in styles:
            cell.border_radius = self._parse_length(styles['border-radius'])
        if 'color' in styles:
            cell.text_color = styles['color']
        if 'font-weight' in styles:
            cell.font_weight = styles['font-weight']

        # 确定单元格类型
        if any(c in classes for c in ['grid-header', 'year-header', 'track-label']):
            cell.cell_type = 'header'
        elif any(c in classes for c in ['row-label', 'team-header']):
            cell.cell_type = 'label'
        elif 'cell-highlight' in classes or 'goal-cell' in classes:
            cell.cell_type = 'highlight'
        else:
            cell.cell_type = 'normal'

        return cell

    def _parse_rd_grid(self, element: Tag) -> GridLayout:
        """解析 rd-grid 类型（研发计划表格）"""
        columns, rows, _ = self._parse_grid_structure(element)

        cells = []
        children = [child for child in element.children if isinstance(child, Tag)]

        # rd-grid 特殊处理：第一行是表头，第一列是行标签
        for i, child in enumerate(children):
            row = i // columns
            col = i % columns

            cell = self._create_grid_cell(child, row, col)

            # 提取内容
            classes = child.get('class', [])

            if 'grid-header' in classes:
                cell.content = child.get_text(strip=True)
                cell.cell_type = 'header'
            elif 'row-label' in classes:
                cell.content = child.get_text(strip=True)
                cell.cell_type = 'label'
            elif 'goal-cell' in classes:
                # goal-cell 包含多行文本，可能包含粗体标记
                content_parts = []
                for content_child in child.children:
                    if isinstance(content_child, Tag):
                        if content_child.name == 'br':
                            content_parts.append('\n')
                        elif content_child.name in ('b', 'strong'):
                            text = content_child.get_text(strip=True)
                            if text:
                                content_parts.append(f'**{text}**')
                        else:
                            text = content_child.get_text(strip=True)
                            if text:
                                content_parts.append(text)
                    elif content_child.strip():
                        content_parts.append(content_child.strip())
                cell.content = ''.join(content_parts).replace('\n ', '\n')
                cell.cell_type = 'highlight'
            elif 'rd-cell' in classes:
                # 解析 feature-item 和 version-tag
                version_tag_el = child.find(class_='version-tag')
                if version_tag_el:
                    cell.version_tag = self._parse_version_tag(version_tag_el)

                for item in child.find_all(class_='feature-item'):
                    feature = self._parse_feature_item(item)
                    if feature.title or feature.description:
                        cell.items.append(feature)

            cells.append(cell)

        return GridLayout(
            grid_type=GridType.RD_GRID,
            columns=columns,
            rows=rows,
            cells=cells,
            css_variables=self.css_parser.variables.copy(),
            has_header=True,
            has_labels=True
        )

    def _parse_matrix_grid(self, element: Tag) -> GridLayout:
        """解析 matrix-grid 类型（矩阵卡片布局）"""
        columns, rows, _ = self._parse_grid_structure(element)

        cells = []
        children = [child for child in element.children if isinstance(child, Tag)]

        for i, child in enumerate(children):
            row = i // columns
            col = i % columns

            cell = self._create_grid_cell(child, row, col)

            # matrix-grid 的卡片内容
            classes = child.get('class', [])

            # 解析卡片标题（包含图标）
            card_header_el = child.find(class_='card-header')
            if card_header_el:
                # 尝试获取图标
                icon_el = card_header_el.find(class_='card-icon')
                title_el = card_header_el.find(class_='card-title')

                icon_text = icon_el.get_text(strip=True) if icon_el else ''
                title_text = title_el.get_text(strip=True) if title_el else ''

                # 组合图标和标题
                if icon_text and title_text:
                    cell.content = f"{icon_text} {title_text}"
                elif title_text:
                    cell.content = title_text
                elif icon_text:
                    cell.content = icon_text

            # 解析列表项
            list_items = child.find_all(class_='list-item')
            for item in list_items:
                item_content_el = item.find(class_='item-content')
                if item_content_el:
                    # 提取 highlight 和 sub-text
                    highlight_el = item_content_el.find(class_='highlight')
                    sub_el = item_content_el.find(class_='sub-text')

                    title = highlight_el.get_text(strip=True) if highlight_el else ''
                    desc = sub_el.get_text(strip=True) if sub_el else ''

                    cell.items.append(FeatureItem(title=title, description=desc))

            cells.append(cell)

        return GridLayout(
            grid_type=GridType.MATRIX_GRID,
            columns=columns,
            rows=rows,
            cells=cells,
            css_variables=self.css_parser.variables.copy(),
            gap=24.0  # matrix-grid 使用更大的 gap
        )

    def _parse_roadmap_grid(self, element: Tag) -> GridLayout:
        """解析 roadmap-grid 类型（时间轴布局）"""
        columns, rows, _ = self._parse_grid_structure(element)

        cells = []
        children = [child for child in element.children if isinstance(child, Tag)]

        # roadmap-grid 有明确的 grid-column 和 grid-row 定义
        for child in children:
            style_str = child.get('style', '')
            row_match = re.search(r'grid-row:\s*(\d+)', style_str)
            col_match = re.search(r'grid-column:\s*(\d+)', style_str)

            row = int(row_match.group(1)) - 1 if row_match else 0
            col = int(col_match.group(1)) - 1 if col_match else 0

            cell = self._create_grid_cell(child, row, col)

            classes = child.get('class', [])

            if 'year-header' in classes:
                # 年份表头
                year_el = child.find(class_='year-label')
                quarter_el = child.find(class_='quarter-label')
                year = year_el.get_text(strip=True) if year_el else ''
                quarter = quarter_el.get_text(strip=True) if quarter_el else ''
                cell.content = f"{year}\n{quarter}" if quarter else year
                cell.cell_type = 'header'
                cell.background_color = '#2563eb'
                cell.text_color = '#ffffff'
            elif 'track-label' in classes:
                cell.content = child.get_text(strip=True).replace('<br>', '\n')
                cell.cell_type = 'label'
                # 根据 track 类型设置颜色
                if 'track-mme' in classes:
                    cell.background_color = '#2563eb'
                elif 'track-dbrain' in classes:
                    cell.background_color = '#0ea5e9'
                elif 'track-assets' in classes:
                    cell.background_color = '#0891b2'
                cell.text_color = '#ffffff'
            elif 'card' in classes:
                # 卡片内容：版本和列表
                version_el = child.find(class_='version')
                if version_el:
                    cell.content = version_el.get_text(strip=True)

                # 解析内容列表
                list_el = child.find(class_='content-list')
                if list_el:
                    for li in list_el.find_all('li', recursive=False):
                        # 获取列表项内容（包括嵌套的 strong 标签）
                        text_parts = []
                        for content in li.contents:
                            if isinstance(content, Tag):
                                if content.name == 'strong':
                                    text_parts.append(f"**{content.get_text(strip=True)}**")
                                else:
                                    text = content.get_text(strip=True)
                                    if text:
                                        text_parts.append(text)
                            elif content.strip():
                                text_parts.append(content.strip())
                        cell.items.append(FeatureItem(
                            title=''.join(text_parts),
                            description=''
                        ))

                # 设置左边框颜色
                if 'mme' in classes:
                    cell.border_left_color = '#2563eb'
                    cell.border_left_width = 4
                elif 'dbrain' in classes:
                    cell.border_left_color = '#0ea5e9'
                    cell.border_left_width = 4
                elif 'assets' in classes:
                    cell.border_left_color = '#0891b2'
                    cell.border_left_width = 4

            cells.append(cell)

        return GridLayout(
            grid_type=GridType.ROADMAP_GRID,
            columns=columns,
            rows=rows,
            cells=cells,
            css_variables=self.css_parser.variables.copy(),
            has_header=True,
            has_labels=True,
            gap=16.0
        )

    def _parse_teams_grid(self, element: Tag) -> GridLayout:
        """解析 teams-grid 类型（团队布局）"""
        columns, rows, _ = self._parse_grid_structure(element)

        cells = []
        children = [child for child in element.children if isinstance(child, Tag)]

        for i, child in enumerate(children):
            row = i // columns
            col = i % columns

            cell = self._create_grid_cell(child, row, col)

            # teams-grid 的列内容
            classes = child.get('class', [])

            if 'team-column' in classes:
                header_el = child.find(class_='team-header')
                if header_el:
                    cell.content = header_el.get_text(strip=True)
                    cell.cell_type = 'header'

                # 解析 role-card
                role_cards = child.find_all(class_='role-card')
                for card in role_cards:
                    title_el = card.find(class_='role-title')
                    desc_el = card.find(class_='role-desc')

                    title = title_el.get_text(strip=True) if title_el else ''
                    desc = desc_el.get_text(strip=True) if desc_el else ''

                    cell.items.append(FeatureItem(title=title, description=desc))

            cells.append(cell)

        return GridLayout(
            grid_type=GridType.TEAMS_GRID,
            columns=columns,
            rows=rows,
            cells=cells,
            css_variables=self.css_parser.variables.copy(),
            gap=24.0
        )

    def _parse_mechanisms_grid(self, element: Tag) -> GridLayout:
        """解析 mechanisms-grid 类型（机制网格）"""
        columns, rows, _ = self._parse_grid_structure(element)

        cells = []
        children = [child for child in element.children if isinstance(child, Tag)]

        for i, child in enumerate(children):
            row = i // columns
            col = i % columns

            cell = self._create_grid_cell(child, row, col)

            # mechanisms-grid 的卡片内容
            title_el = child.find(class_='mech-title')
            desc_el = child.find(class_='mech-desc')

            if title_el:
                cell.content = title_el.get_text(strip=True)
            if desc_el:
                cell.items.append(FeatureItem(
                    title='',
                    description=desc_el.get_text(strip=True)
                ))

            cells.append(cell)

        return GridLayout(
            grid_type=GridType.MECHANISMS_GRID,
            columns=columns,
            rows=rows,
            cells=cells,
            css_variables=self.css_parser.variables.copy(),
            gap=20.0
        )

    def _parse_generic_grid(self, element: Tag) -> GridLayout:
        """解析通用 grid"""
        columns, rows, _ = self._parse_grid_structure(element)

        cells = []
        children = [child for child in element.children if isinstance(child, Tag)]

        for i, child in enumerate(children):
            row = i // columns
            col = i % columns

            cell = self._create_grid_cell(child, row, col)
            cell.content = child.get_text(strip=True)

            cells.append(cell)

        return GridLayout(
            grid_type=GridType.GENERIC_GRID,
            columns=columns,
            rows=rows,
            cells=cells,
            css_variables=self.css_parser.variables.copy()
        )

    def _parse_feature_item(self, element: Tag) -> FeatureItem:
        """解析功能项"""
        title_el = element.find(class_='f-title')
        desc_el = element.find(class_='f-desc')

        title = title_el.get_text(strip=True) if title_el else None
        desc = desc_el.get_text(strip=True) if desc_el else None

        return FeatureItem(title=title or "", description=desc or "")

    def _parse_version_tag(self, element: Tag) -> VersionTag:
        """解析版本标签"""
        classes = element.get('class', [])
        text = element.get_text(strip=True)

        tag_type = None
        if 'tag-alpha' in classes:
            tag_type = 'alpha'
        elif 'tag-beta' in classes:
            tag_type = 'beta'
        elif 'tag-release' in classes:
            tag_type = 'release'

        return VersionTag(text=text, tag_type=tag_type)
