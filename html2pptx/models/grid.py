"""
Grid 布局数据模型
"""
from dataclasses import dataclass, field
from typing import List, Optional, Dict, Any
from bs4 import Tag
from enum import Enum


class GridType(Enum):
    """Grid 类型"""
    RD_GRID = "rd_grid"  # 研发计划表格型
    MATRIX_GRID = "matrix_grid"  # 矩阵卡片型（2x2）
    ROADMAP_GRID = "roadmap_grid"  # 时间轴型
    TEAMS_GRID = "teams_grid"  # 团队布局
    MECHANISMS_GRID = "mechanisms_grid"  # 机制网格
    GENERIC_GRID = "generic_grid"  # 通用网格


@dataclass
class FeatureItem:
    """功能项"""
    title: str
    description: str


@dataclass
class VersionTag:
    """版本标签"""
    text: str
    tag_type: str  # 'alpha', 'beta', 'release'


@dataclass
class GridCell:
    """网格单元格"""
    row: int
    col: int
    element: Tag
    content: str = None
    version_tag: Optional[VersionTag] = None
    items: List[FeatureItem] = field(default_factory=list)
    row_span: int = 1  # rowspan 属性
    col_span: int = 1  # colspan 属性
    cell_type: str = "normal"  # normal, header, label, highlight

    # 样式属性
    background_color: Optional[str] = None
    border_left_color: Optional[str] = None
    border_left_width: Optional[float] = None
    border_top_color: Optional[str] = None
    border_top_width: Optional[float] = None
    border_radius: Optional[float] = None
    text_color: Optional[str] = None
    font_weight: Optional[str] = None

    def __post_init__(self):
        # 提取内容
        if self.content is None:
            self.content = self.element.get_text(strip=True) if self.element else ""


@dataclass
class GridLayout:
    """网格布局"""
    grid_type: GridType
    columns: int
    rows: int
    cells: List[GridCell]
    css_variables: Dict[str, str] = field(default_factory=dict)
    column_widths: List[float] = field(default_factory=list)  # 每列宽度
    row_heights: List[float] = field(default_factory=list)  # 每行高度
    gap: float = 2.0  # grid gap 间距

    # 额外属性
    has_header: bool = False  # 是否有表头行
    has_labels: bool = False  # 是否有行标签列
