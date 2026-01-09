"""
Playwright渲染器 - Playwright Renderer

使用Playwright将HTML元素渲染为图片。
"""

import os
import asyncio
from typing import Optional, Tuple, Dict, List
from playwright.async_api import async_playwright, Browser, Page, BrowserContext

from .config import RenderConfig
from ..models.hybrid import RenderError


class PlaywrightRenderer:
    """使用Playwright渲染HTML元素为图片"""

    def __init__(self, config: Optional[RenderConfig] = None):
        """
        初始化Playwright渲染器

        参数:
            config: 渲染配置
        """
        self.config = config or RenderConfig()
        self.playwright = None
        self.browser: Optional[Browser] = None
        self.page: Optional[Page] = None
        self._temp_files: List[str] = []
        self._initialized = False

    async def __aenter__(self):
        """异步上下文管理器入口"""
        await self.initialize()
        return self

    async def __aexit__(self, exc_type, exc_val, exc_tb):
        """异步上下文管理器退出"""
        await self.cleanup()

    async def initialize(self):
        """初始化浏览器"""
        if self._initialized:
            return

        try:
            self.playwright = await async_playwright().start()
            self.browser = await self.playwright.chromium.launch(
                headless=True,
                args=['--no-sandbox', '--disable-dev-shm-usage']
            )

            self.page = await self.browser.new_page(
                viewport=self.config.viewport,
                device_scale_factor=self.config.device_scale_factor
            )

            self._initialized = True

        except Exception as e:
            await self.cleanup()
            raise RenderError(f"初始化Playwright浏览器失败: {e}") from e

    async def render_element(
        self,
        element_html: str,
        styles: Optional[Dict[str, str]] = None,
        bounds: Optional[Tuple[int, int, int, int]] = None,
        width: Optional[int] = None,
        height: Optional[int] = None
    ) -> bytes:
        """
        渲染单个元素为图片

        参数:
            element_html: 元素的HTML字符串
            styles: CSS样式字典
            bounds: (x, y, width, height) 元素边界（用于裁剪）
            width: 自定义渲染宽度
            height: 自定义渲染高度

        返回:
            bytes: PNG图片数据
        """
        if not self._initialized:
            await self.initialize()

        try:
            # 1. 创建临时HTML文档
            html_template = self._create_render_template(
                element_html,
                styles,
                width or self.config.default_width,
                height or self.config.default_height
            )

            # 2. 加载HTML
            await self.page.set_content(
                html_template,
                wait_until='networkidle',
                timeout=self.config.screenshot_timeout
            )

            # 3. 等待字体加载
            await asyncio.sleep(self.config.font_load_delay / 1000)

            # 4. 定位元素
            element_handle = await self.page.query_selector('#render-target')
            if not element_handle:
                raise RenderError("无法定位目标元素 #render-target")

            # 5. 计算边界
            if bounds is None:
                bounds = await self._calculate_element_bounds(element_handle)

            # 6. 截图（使用 Page.screenshot 而不是 Element.screenshot）
            screenshot_bytes = await self.page.screenshot(
                type='png',
                clip={
                    'x': bounds[0],
                    'y': bounds[1],
                    'width': bounds[2],
                    'height': bounds[3]
                },
                timeout=self.config.screenshot_timeout
            )

            return screenshot_bytes

        except Exception as e:
            raise RenderError(f"渲染元素失败: {e}") from e

    async def render_full_page(
        self,
        html_content: str,
        styles: Optional[Dict[str, str]] = None
    ) -> bytes:
        """
        渲染整个页面为图片

        参数:
            html_content: 完整的HTML内容
            styles: 额外的CSS样式

        返回:
            bytes: PNG图片数据
        """
        if not self._initialized:
            await self.initialize()

        try:
            # 1. 创建HTML模板
            html_template = self._create_full_page_template(html_content, styles)

            # 2. 加载HTML
            await self.page.set_content(
                html_template,
                wait_until='networkidle',
                timeout=self.config.screenshot_timeout
            )

            # 3. 等待字体加载
            await asyncio.sleep(self.config.font_load_delay / 1000)

            # 4. 获取页面尺寸
            dimensions = await self.page.evaluate('''() => {
                return {
                    width: document.body.scrollWidth,
                    height: document.body.scrollHeight
                }
            }''')

            # 5. 设置视口大小
            await self.page.set_viewport_size({
                'width': dimensions['width'],
                'height': dimensions['height']
            })

            # 6. 全屏截图
            screenshot_bytes = await self.page.screenshot(
                type='png',
                full_page=True,
                timeout=self.config.screenshot_timeout
            )

            return screenshot_bytes

        except Exception as e:
            raise RenderError(f"渲染页面失败: {e}") from e

    def _create_render_template(
        self,
        element_html: str,
        styles: Optional[Dict[str, str]] = None,
        width: int = None,
        height: int = None
    ) -> str:
        """创建渲染HTML模板"""
        width = width or self.config.default_width
        height = height or self.config.default_height

        style_str = ""
        if styles:
            style_str = "\n    ".join([
                f"{prop}: {value};"
                for prop, value in styles.items()
            ])

        return f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <style>
        * {{
            box-sizing: border-box;
        }}
        body {{
            margin: 0;
            padding: 0;
            font-family: "PingFang SC", "Microsoft YaHei", -apple-system, BlinkMacSystemFont, sans-serif;
            background-color: {self.config.background_color};
            display: flex;
            justify-content: center;
            align-items: center;
            min-height: 100vh;
        }}
        #render-target {{
            {style_str}
            display: inline-block;
            max-width: {width}px;
        }}
    </style>
</head>
<body>
    <div id="render-target">{element_html}</div>
</body>
</html>"""

    def _create_full_page_template(
        self,
        html_content: str,
        styles: Optional[Dict[str, str]] = None
    ) -> str:
        """创建完整页面渲染模板"""
        style_str = ""
        if styles:
            style_str = "\n    ".join([
                f"{prop}: {value};"
                for prop, value in styles.items()
            ])

        return f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <style>
        * {{
            box-sizing: border-box;
        }}
        body {{
            margin: 0;
            padding: 0;
            font-family: "PingFang SC", "Microsoft YaHei", -apple-system, BlinkMacSystemFont, sans-serif;
            background-color: {self.config.background_color};
        }}
    </style>
</head>
<body>
{html_content}
</body>
</html>"""

    async def _calculate_element_bounds(
        self,
        element_handle
    ) -> Tuple[int, int, int, int]:
        """计算元素边界"""
        try:
            # 首先尝试获取 bounding_box
            bounds = await element_handle.bounding_box()
            if bounds:
                return (
                    int(bounds['x']),
                    int(bounds['y']),
                    int(bounds['width']),
                    int(bounds['height'])
                )
        except Exception:
            pass

        # 如果 bounding_box 失败，获取元素自身尺寸
        size = await element_handle.evaluate('''el => {
            return {
                width: el.offsetWidth,
                height: el.offsetHeight
            }
        }''')

        return (0, 0, size['width'], size['height'])

    def register_temp_file(self, path: str):
        """注册临时文件，用于后续清理"""
        self._temp_files.append(path)

    async def cleanup(self):
        """清理资源"""
        # 关闭页面
        if self.page:
            try:
                await self.page.close()
            except Exception:
                pass
            self.page = None

        # 关闭浏览器
        if self.browser:
            try:
                await self.browser.close()
            except Exception:
                pass
            self.browser = None

        # 停止playwright
        if self.playwright:
            try:
                await self.playwright.stop()
            except Exception:
                pass
            self.playwright = None

        # 清理临时文件
        for temp_file in self._temp_files:
            try:
                if os.path.exists(temp_file):
                    os.unlink(temp_file)
            except Exception:
                pass
        self._temp_files.clear()

        self._initialized = False
