"""
混合渲染模块 - Hybrid Rendering Module

提供基于复杂度检测的混合渲染方案：
- 简单内容：DOM解析 -> 可编辑的PPT元素
- 复杂内容：Playwright渲染 -> 完美视觉图片
"""

# 导入数据模型（避免循环导入）
from html2pptx.models.hybrid import RenderStrategy, ConversionError

from .complexity_detector import ComplexityDetector, DetectorConfig
from .config import HybridConfig
from .playwright_renderer import PlaywrightRenderer, RenderConfig, RenderError

__all__ = [
    'ComplexityDetector',
    'RenderStrategy',
    'DetectorConfig',
    'HybridConfig',
    'PlaywrightRenderer',
    'RenderConfig',
    'RenderError',
    'ConversionError',
]
