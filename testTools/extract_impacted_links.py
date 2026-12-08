# encoding: utf-8
"""
@Author: xiaojiao
@Date: 2026/09/16
@Description: 提取表头为['序号','页面标题','路径','模板','更新时间','访问量(7天)','调用链数量']的表格路径列
"""

import asyncio
from datetime import datetime
from playwright.async_api import async_playwright
import pandas as pd
import os

# ============================================================
# HTTP Basic Auth 凭据
# ============================================================
USERNAME = "sria"
PASSWORD = "sria9527$"

FIXED_EXCEL_PATH = "templates/url_data.xlsx"

async def extract_paths(target_url: str,username: str = USERNAME, password: str = PASSWORD):
    """

    异步提取路径（供 Flask 调用）

    Args:
        target_url: SRIA 页面地址
        username: Basic Auth 用户名
        password: Basic Auth 密码

    Returns:
        list: 路径列表
    """
    async with async_playwright() as p:
        browser = await p.chromium.launch(
            headless=True,
            args=["--no-sandbox", "--disable-dev-shm-usage"]
        )

        context = await browser.new_context(
            viewport={"width": 1920, "height": 1080},
            http_credentials={
                "username": USERNAME,
                "password": PASSWORD
            }
        )

        page = await context.new_page()

        # ============================================================
        # 1. 访问页面
        # ============================================================
        print(f"🌐 正在访问: {target_url}")
        try:
            await page.goto(target_url, wait_until="domcontentloaded", timeout=30000)
            print("✅ 页面访问成功")
        except Exception as e:
            print(f"❌ 访问失败: {e}")
            await browser.close()
            return []

        await asyncio.sleep(3)

        # ============================================================
        # 2. 等待表格加载
        # ============================================================
        print("⏳ 等待表格加载...")
        try:
            await page.wait_for_selector("table", timeout=15000)
            print("✅ 表格已加载")
        except:
            print("⚠️ 未找到表格，尝试继续...")

        # ============================================================
        # 3. ✅ 通过表头精确匹配目标表格
        # ============================================================
        print("⏳ 正在提取路径链接...")

        paths = await page.evaluate("""
            () => {
                const results = [];

                // 目标表头（用于匹配）
                const targetHeaders = ['序号', '页面标题', '路径', '模板', '更新时间'];

                // 获取所有表格
                const tables = document.querySelectorAll('table');

                let targetTable = null;
                let pathIndex = -1;

                // 遍历所有表格，找到表头匹配的表格
                for (const table of tables) {
                    const headers = table.querySelectorAll('thead th, thead td');
                    if (headers.length === 0) continue;

                    const headerTexts = Array.from(headers).map(h => h.innerText.trim());

                    // 检查表头是否匹配
                    let matchCount = 0;
                    for (const target of targetHeaders) {
                        if (headerTexts.some(h => h.includes(target))) {
                            matchCount++;
                        }
                    }

                    // 如果大部分表头匹配，就是目标表格
                    if (matchCount >= 3) {
                        targetTable = table;

                        // 找到"路径"列的索引
                        for (let i = 0; i < headerTexts.length; i++) {
                            if (headerTexts[i] === '路径') {
                                pathIndex = i;
                                break;
                            }
                        }
                        break;
                    }
                }

                // ============================================================
                // 提取路径列的链接
                // ============================================================
                if (targetTable && pathIndex >= 0) {
                    const rows = targetTable.querySelectorAll('tbody tr');

                    for (const row of rows) {
                        const cells = row.querySelectorAll('td');
                        if (cells.length > pathIndex) {
                            const cell = cells[pathIndex];

                            // 提取链接显示的文本
                            const link = cell.querySelector('a');
                            if (link) {
                                const text = link.innerText.trim();
                                if (text && text !== '路径') {
                                    results.push(text);
                                }
                    
                            } else {
                                // 没有 <a> 标签，取纯文本
                                const text = cell.innerText.trim();
                                if (text && text !== '路径') {
                                    results.push(text);
                                }
                            }
                        }
                    }
                }

                return results;
            }
        """)

        print(f"📊 共提取 {len(paths)} 条路径链接")
        await browser.close()
        return paths

def extract_path_sync(target_url: str, username: str = USERNAME, password: str = PASSWORD):
    """
    同步提取路径（供 Flask 调用）
    """
    loop = asyncio.new_event_loop()
    asyncio.set_event_loop(loop)
    try:
        return loop.run_until_complete(extract_paths(target_url, username, password))
    finally:
        loop.close()