"""
混合渲染数据模型

定义混合渲染相关的数据类和枚举。
"""

from dataclasses import dataclass
from enum import Enum
from typing import Optional
from html2pptx.core import PPTXElement


class RenderStrategy(Enum):
    """渲染策略枚举"""
    SIMPLE = "simple"      # DOM解析，可编辑
    COMPLEX = "complex"    # Playwright截图，图片


@dataclass
class RenderResult:
    """渲染结果数据类"""
    strategy: RenderStrategy
    element: PPTXElement
    render_time: float = 0.0
    image_path: Optional[str] = None
    error: Optional[str] = None


class ConversionError(Exception):
    """转换错误基类"""
    pass


class RenderError(ConversionError):
    """渲染错误"""
    pass


class DetectorError(ConversionError):
    """检测器错误"""
    pass
