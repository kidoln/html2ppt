"""Parser package"""
from .grid_parser import UniversalGridParser

# 为了向后兼容，保留旧名称
CSSGridParser = UniversalGridParser

__all__ = ['UniversalGridParser', 'CSSGridParser']
