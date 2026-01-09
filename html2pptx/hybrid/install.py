"""
安装脚本 - Install Playwright Browsers

用于安装Playwright所需的浏览器二进制文件。
"""

import sys
import subprocess
import argparse


def install_browsers(browser: str = "chromium"):
    """
    安装Playwright浏览器

    参数:
        browser: 浏览器类型，默认为chromium
    """
    print(f"正在安装Playwright {browser} 浏览器...")
    print("这可能需要几分钟时间，请耐心等待...")

    try:
        # 使用subprocess运行playwright install命令
        result = subprocess.run(
            [sys.executable, "-m", "playwright", "install", browser],
            check=True,
            capture_output=False,
            text=True
        )
        print(f"✓ {browser.capitalize()} 浏览器安装成功！")
        return 0

    except subprocess.CalledProcessError as e:
        print(f"✗ 安装失败: {e}")
        print("\n请尝试以下步骤：")
        print("1. 确保已安装python-pptx和playwright:")
        print("   pip install playwright")
        print("2. 手动运行安装命令:")
        print(f"   python -m playwright install {browser}")
        return 1

    except FileNotFoundError:
        print("✗ 未找到playwright模块")
        print("\n请先安装playwright:")
        print("   pip install playwright")
        return 1


def install_all_browsers():
    """安装所有支持的浏览器"""
    browsers = ["chromium", "firefox", "webkit"]
    print("正在安装所有Playwright浏览器...")

    failed = []
    for browser in browsers:
        print(f"\n--- 安装 {browser} ---")
        if install_browsers(browser) != 0:
            failed.append(browser)

    if failed:
        print(f"\n✗ 以下浏览器安装失败: {', '.join(failed)}")
        return 1
    else:
        print("\n✓ 所有浏览器安装成功！")
        return 0


def main():
    """主函数"""
    parser = argparse.ArgumentParser(
        description="安装Playwright浏览器用于HTML渲染"
    )
    parser.add_argument(
        'browser',
        nargs='?',
        default='chromium',
        choices=['chromium', 'firefox', 'webkit', 'all'],
        help='要安装的浏览器类型（默认: chromium）'
    )

    args = parser.parse_args()

    if args.browser == 'all':
        return install_all_browsers()
    else:
        return install_browsers(args.browser)


if __name__ == "__main__":
    sys.exit(main())
