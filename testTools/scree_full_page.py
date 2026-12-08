# encoding: utf-8

"""
@Author: xiaojiao
@Date: 2026/09/17
@Description: 核心处理逻辑（截图、弹窗处理、图片比对、Excel更新、文件清空）
             - 性能优化版：复用浏览器 + 并发截图 + Chromium 加速参数
"""

from datetime import datetime
import asyncio
import pandas as pd
from playwright.async_api import async_playwright
import os
from PIL import Image
from read_excel import ReadExcelUrl
import numpy as np
from skimage.metrics import structural_similarity as ssim
import shutil


# ============================================================
# 🚀 Chromium 启动参数（集中管理，性能优化）
# ============================================================
CHROMIUM_ARGS = [
    # ---------- 基础参数 ----------
    "--no-sandbox",
    "--disable-dev-shm-usage",
    "--disable-gpu",
    "--disable-software-rasterizer",

    # ---------- 性能优化 ----------
    "--disable-extensions",
    "--disable-plugins",
    "--disable-background-networking",
    "--disable-default-apps",
    "--disable-sync",
    "--disable-translate",
    "--disable-features=TranslateUI",
    "--disable-background-timer-throttling",
    "--disable-backgrounding-occluded-windows",
    "--disable-renderer-backgrounding",
    "--disable-ipc-flooding-protection",
    "--metrics-recording-only",
    "--no-first-run",
    "--no-default-browser-check",
    "--safebrowsing-disable-auto-update",
    "--disable-component-update",
    "--disable-domain-reliability",
    "--disable-client-side-phishing-detection",
    "--disable-hang-monitor",
    "--disable-prompt-on-repost",
    "--disable-popup-blocking",
    "--mute-audio",
    "--hide-scrollbars",
    "--log-level=3",
    "--silent-debugger-extension-api",

    # ---------- 图片优化（保留质量） ----------
    "--force-device-scale-factor=1",
]


# ============================================================
# 清空 results 文件夹
# ============================================================
def clear_results_folder(folder_path: str):
    """清空 results 文件夹"""
    try:
        if not os.path.exists(folder_path):
            return
        deleted_count = 0
        for item in os.listdir(folder_path):
            item_path = os.path.join(folder_path, item)
            if os.path.isfile(item_path) or os.path.islink(item_path):
                os.unlink(item_path)
                deleted_count += 1
            elif os.path.isdir(item_path):
                shutil.rmtree(item_path)
                deleted_count += 1
        print(f"   ✅ 已清空 results 文件夹，共删除 {deleted_count} 个文件")
    except Exception as e:
        print(f"   ⚠️ 清空 results 失败: {e}")


# ============================================================
# 清空 screenshots 文件夹
# ============================================================
def clear_screenshots_folder(folder_path: str):
    """清空 screenshots 文件夹"""
    try:
        deleted_count = 0
        for item in os.listdir(folder_path):
            item_path = os.path.join(folder_path, item)
            if os.path.isfile(item_path) or os.path.islink(item_path):
                os.unlink(item_path)
                deleted_count += 1
            elif os.path.isdir(item_path):
                shutil.rmtree(item_path)
                deleted_count += 1
        print(f"   ✅ 已清空，共删除 {deleted_count} 个文件/文件夹")
    except Exception as e:
        print(f"   ⚠️ 清空失败: {e}")


# ============================================================
# 安全执行 evaluate（带重试）
# ============================================================
async def safe_evaluate(page, script, retries=2):
    """安全执行 page.evaluate，自动处理上下文销毁错误"""
    for attempt in range(retries):
        try:
            current_url = page.url
            if not current_url or current_url == "about:blank":
                return None
            return await page.evaluate(script)
        except Exception as e:
            error_msg = str(e)
            if "Execution context was destroyed" in error_msg or "navigation" in error_msg.lower():
                await asyncio.sleep(0.3)
                continue
            return None
    return None


# ============================================================
# 安全滚动
# ============================================================
async def safe_scroll_to(page, position: str = "bottom"):
    """安全滚动页面"""
    try:
        if position == "bottom":
            await safe_evaluate(page, "window.scrollTo(0, document.body.scrollHeight)")
        elif position == "top":
            await safe_evaluate(page, "window.scrollTo(0, 0)")
    except Exception as e:
        print(f"   ⚠️ 滚动失败: {e}")


# ============================================================
# 安全获取页面高度
# ============================================================
async def safe_get_height(page):
    """安全获取页面高度"""
    try:
        return await safe_evaluate(page, "document.body.scrollHeight") or 0
    except:
        return 0


# ============================================================
# 🚀 优化版：单个页面截图（使用已存在的 page 对象）
# ============================================================
async def capture_single_page(page, url: str, output_path: str):
    """
    使用已有的 page 对象截图（复用浏览器，性能优化）
    """
    try:
        print(f"   🌐 正在访问: {url}")

        # ============================================================
        # 1. 快速加载（load 替代 networkidle）
        # ============================================================
        try:
            await page.goto(url, wait_until="load", timeout=20000)
        except:
            try:
                await page.wait_for_load_state("domcontentloaded", timeout=5000)
            except:
                pass

        # 短暂等待渲染
        await asyncio.sleep(0.5)

        # ============================================================
        # 2. 快速关闭弹窗（只尝试 2 个最常见选择器）
        # ============================================================
        try:
            for selector in [".modal-close", "[class*='close']"]:
                btn = page.locator(selector).first
                if await btn.is_visible(timeout=200):
                    await btn.click(timeout=500)
                    print(f"   🖱️ 弹窗已关闭: {selector}")
                    break
        except:
            pass

        # ============================================================
        # 3. 智能滚动加载（2 次到底 + 1 次到顶）
        # ============================================================
        await safe_scroll_to(page, "bottom")
        await asyncio.sleep(0.5)
        await safe_scroll_to(page, "bottom")  # 触发二次懒加载
        await asyncio.sleep(0.5)
        await safe_scroll_to(page, "top")
        await asyncio.sleep(0.2)

        # ============================================================
        # 4. 等待图片加载（95% 阈值，5 秒超时）
        # ============================================================
        try:
            await page.wait_for_function(
                """
                () => {
                    const images = document.querySelectorAll('img');
                    if (images.length === 0) return true;
                    let loaded = 0;
                    for (const img of images) {
                        if (img.complete && img.naturalWidth > 0) loaded++;
                    }
                    return (loaded / images.length) >= 0.95;
                }
                """,
                timeout=5000
            )
        except:
            pass

        # ============================================================
        # 5. 截图
        # ============================================================
        screenshots = "screenshots"
        os.makedirs(screenshots, exist_ok=True)

        await page.screenshot(
            path=os.path.join(screenshots, output_path),
            full_page=True,
            animations="disabled",
            timeout=15000
        )
        print(f"   ✅ 截图已保存: {output_path}")
        return True

    except Exception as e:
        print(f"   ❌ 截图失败: {e}")
        return False


# ============================================================
# 兼容旧的 handle_all_popups（保留，单独启动浏览器）
# ============================================================
async def handle_all_popups(url: str, output_path: str = None):
    """
    打开链接，检测并处理所有类型的弹窗，然后执行后续操作
    （保留用于单独调用）
    """
    async with async_playwright() as p:
        browser = await p.chromium.launch(
            headless=True,
            args=CHROMIUM_ARGS
        )
        context = await browser.new_context(
            viewport={"width": 1280, "height": 800},
            ignore_https_errors=True
        )

        page = await context.new_page()

        # 处理原生弹窗
        async def handle_dialog(dialog):
            print(f"   🔔 检测到原生弹窗: {dialog.type}")
            await dialog.dismiss()

        page.on("dialog", handle_dialog)

        # 处理新窗口
        async def handle_new_page(new_page):
            print(f"   🪟 检测到新窗口: {new_page.url}")
            await new_page.close()

        context.on("page", handle_new_page)

        # 执行截图
        await capture_single_page(page, url, output_path)

        await browser.close()


# ============================================================
# 并发截图（同时截取 pre 和 on）- 保留兼容
# ============================================================
async def capture_both(url1: str, url2: str, country: str, timestamp: str):
    """
    并发截取 pre 和 on 环境的截图（每次启动浏览器）
    """
    pre_page = f"{country}_pre_{timestamp}.png"
    on_page = f"{country}_on_{timestamp}.png"

    async with async_playwright() as p:
        browser = await p.chromium.launch(
            headless=True,
            args=CHROMIUM_ARGS
        )
        context = await browser.new_context(
            viewport={"width": 1280, "height": 800},
            ignore_https_errors=True
        )

        page1 = await context.new_page()
        page2 = await context.new_page()

        try:
            await asyncio.gather(
                capture_single_page(page1, url1, pre_page),
                capture_single_page(page2, url2, on_page)
            )
        finally:
            await browser.close()

    return pre_page, on_page


# ============================================================
# 🚀 核心优化：批量截图（一次启动浏览器，处理所有页面）
# ============================================================
async def batch_capture(urls_data: list, concurrency: int = 4, on_item_complete=None):
    """
    批量截图（一次启动浏览器，并发处理所有页面）

    Args:
        urls_data: [{'row_index': 1, 'country': 'CL', 'url1': 'xxx', 'url2': 'yyy', 'timestamp': 'xxx'}, ...]
        concurrency: 并发数
        on_item_complete: 回调函数 async def callback(result)

    Returns:
        list: [{'row_index': 1, 'country': 'CL', 'pre_page': 'xxx.png', 'on_page': 'yyy.png', 'success': True}, ...]
    """
    results = []

    async with async_playwright() as p:
        browser = await p.chromium.launch(
            headless=True,
            args=CHROMIUM_ARGS
        )

        semaphore = asyncio.Semaphore(concurrency)

        async def process_one(item):
            async with semaphore:
                # ✅ 从 item 中取出所有关键信息
                row_index = item.get('row_index', -1)
                country = item['country']
                url1 = item['url1']
                url2 = item['url2']
                timestamp = item['timestamp']

                pre_page = f"{country}_pre_{timestamp}.png"
                on_page = f"{country}_on_{timestamp}.png"
                try:
                    context = await browser.new_context(
                        viewport={"width": 1280, "height": 800},
                        ignore_https_errors=True
                    )

                    page1 = await context.new_page()
                    page2 = await context.new_page()

                    print(f"\n🔄 [{country}] (row {row_index}) 开始截图...")


                    await asyncio.gather(
                        capture_single_page(page1, url1, pre_page),
                        capture_single_page(page2, url2, on_page)

                    )

                    print(f"✅ [{country}] (row {row_index}) 截图完成")

                    result = {
                        'row_index': row_index,      # ✅ 保留 row_index
                        'country': country,
                        'pre_page': pre_page,
                        'on_page': on_page,
                        'success': True
                    }
                except Exception as e:
                    print(f"❌ [{country}] (row {row_index}) 截图失败: {e}")
                    result = {
                        'row_index': row_index,      # ✅ 保留 row_index
                        'country': country,
                        'pre_page': pre_page,
                        'on_page': on_page,
                        'success': False,
                        'error': str(e)
                    }
                finally:
                    await context.close()

                # ✅ 实时回调
                if on_item_complete:
                    try:
                        await on_item_complete(result)
                    except Exception as e:
                        print(f"⚠️ 回调失败: {e}")

                return result

        tasks = [process_one(item) for item in urls_data]
        results = await asyncio.gather(*tasks)

        await browser.close()

    return results


# ============================================================
# 图片比对：使用 SSIM（结构相似性）
# ============================================================
def img_comparison_ssim(pre_img_path: str, on_img_path: str) -> dict:
    """使用 SSIM（结构相似性）比对两张图片"""
    result = {
        'visual_match': False,
        'ssim_score': 0.0,
        'size_match': False,
        'pre_size': None,
        'on_size': None,
        'details': ''
    }

    try:
        pre_img = Image.open(pre_img_path).convert('RGB')
        on_img = Image.open(on_img_path).convert('RGB')

        pre_size = pre_img.size
        on_size = on_img.size
        result['pre_size'] = pre_size
        result['on_size'] = on_size

        if pre_size != on_size:
            result['size_match'] = False
            result['details'] += f"⚠️ 尺寸不一致，pre: {pre_size}, on: {on_size}\n"

            target_width = min(pre_size[0], on_size[0])
            target_height = min(pre_size[1], on_size[1])
            pre_resized = pre_img.resize((target_width, target_height))
            on_resized = on_img.resize((target_width, target_height))
            result['details'] += f"已调整到: ({target_width}, {target_height})\n"
        else:
            result['size_match'] = True
            pre_resized = pre_img
            on_resized = on_img

        pre_arr = np.array(pre_resized)
        on_arr = np.array(on_resized)

        ssim_score = ssim(pre_arr, on_arr, channel_axis=2)
        result['ssim_score'] = round(ssim_score, 4)

        if ssim_score >= 0.9:
            result['visual_match'] = True
            result['details'] += f"✅ 视觉匹配，SSIM: {ssim_score:.4f}"
        elif ssim_score >= 0.7:
            result['visual_match'] = True
            result['details'] += f"⚠️ 基本匹配，SSIM: {ssim_score:.4f}"
        else:
            result['visual_match'] = False
            result['details'] += f"❌ 视觉不匹配，SSIM: {ssim_score:.4f}"

    except Exception as e:
        result['details'] = f"❌ 比对出错: {str(e)}"

    return result


# ============================================================
# 更新 Excel 结果
# ============================================================
# ============================================================
# 更新 Excel 结果
# ============================================================
def update_excel_result(excel_path: str, results: list):
    """将比对结果写进excel的result列"""
    try:
        df = pd.read_excel(excel_path)

        # 清空 result 列
        if 'result' not in df.columns:
            df['result'] = ''
        else:
            df['result'] = ''

        print(f"\n📊 开始写入 Excel，共 {len(results)} 条结果")
        print(f"📋 Excel 共 {len(df)} 行")

        # ✅ 按 row_index 排序，确保顺序写入
        results_sorted = sorted(results, key=lambda x: x.get('row_index', -1))

        written_count = 0
        for result in results_sorted:
            row_index = result.get('row_index', -1)
            country = result.get('country', '')
            test_result = result.get('test_result', 'FAIL')
            comparison = result.get('comparison', {})
            pre_screenshot = result.get('pre_screenshot', 'N/A')
            on_screenshot = result.get('on_screenshot', 'N/A')

            if comparison:
                ssim_score = comparison.get('ssim_score', 0)
                size_match = comparison.get('size_match', False)
                # pre_size = comparison.get('pre_size', 'N/A')
                # on_size = comparison.get('on_size', 'N/A')

                detail = f"{test_result}，SSIM: {ssim_score:.4f}"
                # if not size_match:
                #     # detail += f"，尺寸: {pre_size} → {on_size}（不一致）"

                if test_result == 'PASS':
                    # ✅ 成功：保持原样，不加截图文件名
                    if ssim_score >= 0.9:
                        detail += " ✅ 高度一致"
                    else:
                        detail += " ⚠️ 基本一致"

                elif test_result == 'FAIL':
                    # ✅ 失败：添加尺寸信息 + 截图文件名
                    # if not size_match:
                        # detail += f"，尺寸: {pre_size} → {on_size}（不一致）"
                    detail += " ❌ 差异较大"
                    # ✅ 失败时追加截图文件名
                    detail += f"\n   pre截图: {pre_screenshot}"
                    detail += f"\n   on截图:  {on_screenshot}"

                else:  # ERROR
                    # ✅ 错误：追加截图文件名 + 错误信息
                    detail = f"ERROR，截图失败"
                    detail += f"\n   pre截图: {pre_screenshot}"
                    detail += f"\n   on截图:  {on_screenshot}"
                    if result.get('error'):
                        detail += f"\n   错误信息: {result.get('error')}"
            else:
                #无对比结果 = 截图失败
                detail = f"{test_result}，截图失败"
                detail += f"\n   pre截图: {pre_screenshot}"
                detail += f"\n   on截图:  {on_screenshot}"



            # ✅ 按 row_index 写入
            if row_index > 0 and row_index <= len(df):
                df.loc[row_index - 1, 'result'] = detail
                written_count += 1
                print(f"   ✅ 第 {row_index} 行 ({country}): {detail}")
            else:
                print(f"   ⚠️ row_index={row_index} 超出范围（Excel 共 {len(df)} 行），跳过")

        print(f"📊 共写入 {written_count} 条结果")

        df.to_excel(excel_path, index=False)
        print(f"✅ Excel文件已保存: {excel_path}")
    except Exception as e:
        print(f"❌ 更新 Excel 失败: {e}")
        import traceback
        traceback.print_exc()


# ============================================================
# 导出供外部使用的函数列表
# ============================================================
__all__ = [
    'clear_screenshots_folder',
    'clear_results_folder',
    'capture_single_page',
    'handle_all_popups',
    'capture_both',
    'batch_capture',
    'img_comparison_ssim',
    'update_excel_result',
    'CHROMIUM_ARGS',
]


# ============================================================
# 主流程（调试用）
# ============================================================
async def main():
    clear_screenshots_folder("screenshots")
    excel_url = ReadExcelUrl()
    excel_data = excel_url.read_excel_data()

    # 准备批量任务
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    batch_data = []
    for index, item in enumerate(excel_data, 1):
        country = item.get('country', f'row_{index}')
        pre_url = item.get('pre_url', '')
        on_url = item.get('on_url', '')

        if not pre_url or not on_url:
            continue

        batch_data.append({
            'row_index': index,
            'country': country,
            'url1': pre_url,
            'url2': on_url,
            'timestamp': f"{timestamp}_{index:03d}"
        })

    print(f"🚀 开始批量截图，共 {len(batch_data)} 个页面...")
    capture_results = await batch_capture(batch_data, concurrency=4)

    # 比对
    all_results = []
    for result in capture_results:
        row_index = next((d['row_index'] for d in batch_data if d['country'] == result['country']), -1)
        country = result['country']

        if result.get('success'):
            pre_path = os.path.join("screenshots", result['pre_page'])
            on_path = os.path.join("screenshots", result['on_page'])

            comparison = img_comparison_ssim(pre_path, on_path)
            test_result = 'PASS' if comparison['visual_match'] else 'FAIL'

            all_results.append({
                'row_index': row_index,
                'country': country,
                'test_result': test_result,
                'comparison': comparison,
            })

    update_excel_result("url_data.xlsx", all_results)

    print("\n" + "=" * 60)
    print("📊 测试汇总报告")
    print("=" * 60)
    pass_count = sum(1 for r in all_results if r['test_result'] == 'PASS')
    fail_count = len(all_results) - pass_count
    print(f"   ✅ PASS: {pass_count}")
    print(f"   ❌ FAIL: {fail_count}")
    print(f"\n📁 截图保存在: screenshots/")


if __name__ == "__main__":
    asyncio.run(main())