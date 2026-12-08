# encoding: utf-8
"""
@Author: xiaojiao
@Date: 2026/09/17
@Description: Flask 后端，处理 Excel 上传和测试执行（性能优化版）
"""

import os
import json
import asyncio
import shutil
import zipfile
from datetime import datetime
from flask import Flask, request, render_template, jsonify, Response, stream_with_context, send_file
from werkzeug.utils import secure_filename
import pandas as pd

# ============================================================
# 从核心测试模块导入函数（新增 batch_capture）
# ============================================================
from scree_full_page import (
    clear_screenshots_folder,
    clear_results_folder,
    handle_all_popups,
    capture_both,
    batch_capture,          # 🆕 批量截图（性能优化）
    img_comparison_ssim,
    update_excel_result
)
from read_excel import ReadExcelUrl

# ============================================================
# 创建 Flask app
# ============================================================
app = Flask(__name__)

# ============================================================
# 配置
# ============================================================
app.config['UPLOAD_FOLDER'] = 'uploads'
app.config['SCREENSHOTS_FOLDER'] = 'screenshots'
app.config['RESULTS_FOLDER'] = 'results'
app.config['TEMPLATE_FOLDER'] = 'templates'
app.config['MAX_CONTENT_LENGTH'] = 50 * 1024 * 1024

ALLOWED_EXTENSIONS = {'xlsx', 'xls'}

# 模板文件名
TEMPLATE_FILE = 'url_data.xlsx'

# 国家配置表路径
COUNTRY_CONFIG_PATH = os.path.join(app.config['TEMPLATE_FOLDER'], 'country_config.xlsx')

# 截图ZIP文件名
SCREENSHOTS_ZIP_NAME = 'screenshots.zip'

# 🆕 并发数（可根据服务器配置调整：4~8）
CAPTURE_CONCURRENCY = 4

# 创建必要的文件夹
os.makedirs(app.config['UPLOAD_FOLDER'], exist_ok=True)
os.makedirs(app.config['SCREENSHOTS_FOLDER'], exist_ok=True)
os.makedirs(app.config['RESULTS_FOLDER'], exist_ok=True)
os.makedirs(app.config['TEMPLATE_FOLDER'], exist_ok=True)


# ============================================================
# 工具函数
# ============================================================
def allowed_file(filename):
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS


def send_event(event_type, message):
    """发送 SSE 事件"""
    return f"data: {json.dumps({'type': event_type, 'message': message, 'timestamp': datetime.now().strftime('%H:%M:%S')})}\n\n"


def get_template_path():
    """获取模板文件路径"""
    template_path = os.path.join(app.config['TEMPLATE_FOLDER'], TEMPLATE_FILE)

    if os.path.exists(template_path):
        print(f"✅ 找到模板文件: {template_path}")
        return template_path
    else:
        print(f"❌ 模板文件不存在: {template_path}")
        return None


# ============================================================
# 截图打包功能
# ============================================================
def pack_screenshots():
    """打包 screenshots 文件夹下的所有截图，返回 ZIP 文件路径"""
    screenshot_dir = app.config['SCREENSHOTS_FOLDER']
    results_dir = app.config['RESULTS_FOLDER']
    zip_path = os.path.join(results_dir, SCREENSHOTS_ZIP_NAME)

    os.makedirs(results_dir, exist_ok=True)

    if os.path.exists(zip_path):
        os.remove(zip_path)

    if not os.path.exists(screenshot_dir):
        return None

    png_files = [f for f in os.listdir(screenshot_dir) if f.endswith('.png')]

    if not png_files:
        return None

    with zipfile.ZipFile(zip_path, 'w', zipfile.ZIP_DEFLATED) as zipf:
        for f in png_files:
            file_path = os.path.join(screenshot_dir, f)
            zipf.write(file_path, f)

    return zip_path


# ============================================================
# 国家配置接口
# ============================================================
@app.route('/get_countries')
def get_countries():
    """获取所有国家列表"""
    try:
        if not os.path.exists(COUNTRY_CONFIG_PATH):
            return jsonify({'error': '国家配置文件不存在'}), 404

        df = pd.read_excel(COUNTRY_CONFIG_PATH)
        df = df.fillna('')

        countries = df['country'].astype(str).tolist()
        return jsonify({'countries': countries})
    except Exception as e:
        return jsonify({'error': str(e)}), 500


@app.route('/get_country_config/<country>')
def get_country_config(country):
    """根据国家代码获取 url / pre_url_id / url_id"""
    try:
        if not os.path.exists(COUNTRY_CONFIG_PATH):
            return jsonify({'error': '国家配置文件不存在'}), 404

        df = pd.read_excel(COUNTRY_CONFIG_PATH)
        df = df.fillna('')

        row = df[df['country'].astype(str) == country]
        if row.empty:
            return jsonify({'error': f'未找到国家: {country}'}), 404

        row = row.iloc[0]
        return jsonify({
            'country': str(row['country']),
            'url': str(row['url']),
            'pre_url_id': str(row['pre_url_id']),
            'url_id': str(row['url_id'])
        })
    except Exception as e:
        return jsonify({'error': str(e)}), 500


# ============================================================
# 提取影响的页面路径
# ============================================================
@app.route('/extract_pages', methods=['POST'])
def extract_pages():
    """接收前端传入的链接，提取该链接对应的"影响的页面"路径"""
    try:
        from extract_impacted_links import extract_path_sync

        data = request.get_json()
        target_url = data.get('target_url', '').strip()

        if not target_url:
            return jsonify({'error': '链接不能为空'}), 400

        if not (target_url.startswith('http://') or target_url.startswith('https://')):
            return jsonify({'error': '链接格式不正确，必须以 http:// 或 https:// 开头'}), 400

        print(f"🔗 开始提取: {target_url}")

        paths = extract_path_sync(target_url)

        print(f"✅ 提取完成，共 {len(paths)} 条路径")

        return jsonify({
            'success': True,
            'paths': paths,
            'count': len(paths)
        })

    except Exception as e:
        import traceback
        error_detail = traceback.format_exc()
        print(f"❌ 提取失败: {error_detail}")
        return jsonify({
            'error': str(e),
            'traceback': error_detail
        }), 500


# ============================================================
# 保存模板
# ============================================================
@app.route('/save_template', methods=['POST'])
def save_template():
    """保存模板数据到 url_data.xlsx"""
    try:
        data = request.get_json()
        country = data.get('country', '')
        url = data.get('url', '')
        pre_url_id = data.get('pre_url_id', '')
        url_id = data.get('url_id', '')
        pages = data.get('pages', [])

        if not country or not url:
            return jsonify({'error': '国家或URL不能为空'}), 400

        rows = []
        if pages:
            for page in pages:
                rows.append({
                    'country': country,
                    'url': url,
                    'pre_url_id': pre_url_id,
                    'url_id': url_id,
                    'page_url': page
                })
        else:
            rows.append({
                'country': country,
                'url': url,
                'pre_url_id': pre_url_id,
                'url_id': url_id,
                'page_url': ''
            })

        df = pd.DataFrame(rows)

        template_path = os.path.join(app.config['TEMPLATE_FOLDER'], TEMPLATE_FILE)
        df.to_excel(template_path, index=False)

        print(f"✅ 模板已保存: {template_path}")
        print(f"   共 {len(rows)} 行数据")

        return jsonify({
            'success': True,
            'message': f'已保存 {len(rows)} 行数据',
            'file': TEMPLATE_FILE
        })

    except Exception as e:
        import traceback
        return jsonify({'error': str(e), 'traceback': traceback.format_exc()}), 500


# ============================================================
# 直接执行模板测试（无需上传）
# ============================================================
@app.route('/run_test_from_template', methods=['POST'])
def run_test_from_template():
    """直接执行模板中的测试（无需上传）"""
    try:
        template_path = os.path.join(app.config['TEMPLATE_FOLDER'], TEMPLATE_FILE)

        if not os.path.exists(template_path):
            return jsonify({'error': '模板文件不存在，请先保存模板'}), 404

        # 复制模板到上传目录
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        saved_filename = f"{timestamp}_template_{TEMPLATE_FILE}"
        filepath = os.path.join(app.config['UPLOAD_FOLDER'], saved_filename)
        shutil.copy(template_path, filepath)

        print(f"✅ 模板已复制到上传目录: {filepath}")

        # 同步生成器包装异步生成器
        def sync_generator():
            loop = asyncio.new_event_loop()
            asyncio.set_event_loop(loop)
            try:
                async_gen = run_test_and_stream(filepath, TEMPLATE_FILE)
                while True:
                    try:
                        item = loop.run_until_complete(async_gen.__anext__())
                        yield item
                    except StopAsyncIteration:
                        break
            finally:
                loop.close()

        return Response(
            stream_with_context(sync_generator()),
            mimetype='text/event-stream',
            headers={
                'Cache-Control': 'no-cache',
                'X-Accel-Buffering': 'no'
            }
        )

    except Exception as e:
        import traceback
        return jsonify({'error': str(e), 'traceback': traceback.format_exc()}), 500


# ============================================================
# 下载截图
# ============================================================
@app.route('/download_screenshots')
def download_screenshots():
    """下载所有截图（打包为ZIP）"""
    try:
        screenshot_dir = app.config['SCREENSHOTS_FOLDER']

        if not os.path.exists(screenshot_dir):
            return jsonify({'error': '截图目录不存在'}), 404

        png_files = [f for f in os.listdir(screenshot_dir) if f.endswith('.png')]

        if not png_files:
            return jsonify({'error': '没有截图可下载，请先执行测试'}), 404

        zip_path = pack_screenshots()

        if not zip_path or not os.path.exists(zip_path):
            return jsonify({'error': '打包截图失败'}), 500

        return send_file(
            zip_path,
            as_attachment=True,
            download_name=f'screenshots_{datetime.now().strftime("%Y%m%d_%H%M%S")}.zip',
            mimetype='application/zip'
        )

    except Exception as e:
        return jsonify({'error': str(e)}), 500


@app.route('/check_screenshots')
def check_screenshots():
    """检查是否有截图可下载"""
    try:
        screenshot_dir = app.config['SCREENSHOTS_FOLDER']

        if not os.path.exists(screenshot_dir):
            return jsonify({'has_screenshots': False, 'count': 0})

        png_files = [f for f in os.listdir(screenshot_dir) if f.endswith('.png')]

        return jsonify({
            'has_screenshots': len(png_files) > 0,
            'count': len(png_files)
        })

    except Exception as e:
        return jsonify({'has_screenshots': False, 'count': 0, 'error': str(e)})


# ============================================================
# 🚀 核心测试执行（异步函数）- 批量截图优化版
# ============================================================
async def run_test_and_stream(filepath, original_filename):
    """
    执行测试并流式输出日志（实时对比结果）
    """
    try:
        yield send_event('start', '🚀 开始执行自动化测试...')

        # 清空截图文件夹
        yield send_event('log', '🧹 正在清空截图文件夹...')
        clear_screenshots_folder("screenshots")

        # 清空 results 文件夹
        yield send_event('log', '🧹 正在清空结果文件夹...')
        clear_results_folder(app.config['RESULTS_FOLDER'])

        # 读取 Excel
        yield send_event('log', '📊 正在读取 Excel 文件...')
        excel_reader = ReadExcelUrl(filepath)
        excel_data = excel_reader.read_excel_data()

        if not excel_data:
            yield send_event('error', '❌ Excel 文件为空或格式不正确')
            yield send_event('complete', '❌ 测试终止')
            return

        total = len(excel_data)
        yield send_event('log', f'📊 共读取 {total} 行数据')

        if excel_reader.df is not None:
            columns = list(excel_reader.df.columns)
            yield send_event('log', f'📋 列名: {columns}')

        # ============================================================
        # ✅ 准备批量任务数据（保留 row_index）
        # ============================================================
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        batch_data = []
        for index, item in enumerate(excel_data, 1):
            country = item.get('country', f'row_{index}')
            pre_url = item.get('pre_url', '')
            on_url = item.get('on_url', '')

            if not pre_url or not on_url:
                yield send_event('warning', f'   [{country}] ⚠️ URL 为空，跳过')
                continue

            batch_data.append({
                'row_index': index,           # ✅ 关键：保存 row_index
                'country': country,
                'url1': pre_url,
                'url2': on_url,
                'timestamp': f"{timestamp}_{index:03d}"
            })

        if not batch_data:
            yield send_event('error', '❌ 没有可用的 URL 数据')
            yield send_event('complete', '❌ 测试终止')
            return

        # ============================================================
        # 🚀 开始批量截图
        # ============================================================
        yield send_event('log', f'\n{"=" * 50}')
        yield send_event('log', f'🚀 开始批量截图，共 {len(batch_data)} 个页面...')
        yield send_event('log', f'⚡ 并发模式：{CAPTURE_CONCURRENCY} 个任务同时进行')
        yield send_event('log', f'{"=" * 50}')

        start_time = datetime.now()

        # ✅ 队列收集实时结果
        result_queue = asyncio.Queue()
        all_results = []

        # ✅ 回调：截图完成 → 立即对比 → 放入队列
        async def on_item_complete(capture_result):
            """截图完成后立即执行对比"""
            # ✅ 直接从 capture_result 中取 row_index
            row_index = capture_result.get('row_index', -1)
            country = capture_result['country']

            if capture_result.get('success'):
                pre_path = os.path.join("screenshots", capture_result['pre_page'])
                on_path = os.path.join("screenshots", capture_result['on_page'])

                comparison = img_comparison_ssim(pre_path, on_path)
                test_result = 'PASS' if comparison['visual_match'] else 'FAIL'
                ssim_score = comparison.get('ssim_score', 0)

                final_result = {
                    'row_index': row_index,     # ✅ 保留 row_index
                    'country': country,
                    'test_result': test_result,
                    'comparison': comparison,
                    'pre_screenshot': capture_result['pre_page'],
                    'on_screenshot': capture_result['on_page'],
                    'ssim_score': ssim_score
                }
            else:
                final_result = {
                    'row_index': row_index,     # ✅ 保留 row_index
                    'country': country,
                    'test_result': 'ERROR',
                    'comparison': {},
                    'error': capture_result.get('error', '截图失败')
                }

            await result_queue.put(final_result)

        # ✅ 启动批量截图任务（不等待完成）
        batch_task = asyncio.create_task(
            batch_capture(batch_data, concurrency=CAPTURE_CONCURRENCY, on_item_complete=on_item_complete)
        )

        # ✅ 实时读取队列并输出日志
        completed_count = 0
        total_items = len(batch_data)

        while completed_count < total_items:
            try:
                result = await asyncio.wait_for(result_queue.get(), timeout=1.0)

                completed_count += 1
                country = result['country']
                row_index = result['row_index']
                test_result = result['test_result']

                if test_result == 'PASS':
                    ssim_score = result.get('ssim_score', 0)
                    yield send_event('log',
                                     f'   [{completed_count}/{total_items}] [行{row_index}] [{country}] ✅ PASS (SSIM: {ssim_score:.4f})')
                elif test_result == 'FAIL':
                    ssim_score = result.get('ssim_score', 0)
                    yield send_event('log',
                                     f'   [{completed_count}/{total_items}] [行{row_index}] [{country}] ❌ FAIL (SSIM: {ssim_score:.4f})')
                    yield send_event('log',
                                     f'  🔗 pre_url: {pre_url}')
                else:
                    error = result.get('error', '未知错误')
                    yield send_event('error',
                                     f'   [{completed_count}/{total_items}] [行{row_index}] [{country}] ⚠️ ERROR: {error}')
                    yield send_event('log',
                                     f'  🔗 pre_url: {pre_url}')

                all_results.append(result)

            except asyncio.TimeoutError:
                if batch_task.done():
                    break
                continue

        # 等待批量任务完成
        await batch_task

        elapsed = (datetime.now() - start_time).total_seconds()
        yield send_event('log', f'\n✅ 所有截图和对比完成，耗时 {elapsed:.1f} 秒')
        yield send_event('log', f'📊 共收集 {len(all_results)} 条结果')

        # ============================================================
        # 生成结果文件
        # ============================================================
        yield send_event('log', '\n📝 正在生成结果文件...')

        result_timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        base_name = os.path.splitext(original_filename)[0]
        result_filename = f"result_{result_timestamp}_{base_name}.xlsx"
        result_file_path = os.path.join(app.config['RESULTS_FOLDER'], result_filename)

        shutil.copy(filepath, result_file_path)

        # ✅ 打印所有结果的 row_index，便于调试
        print("\n" + "=" * 60)
        print("📋 结果汇总（按 row_index 排序）：")
        all_results_sorted = sorted(all_results, key=lambda x: x['row_index'])
        for r in all_results_sorted:
            print(f"   row_index={r['row_index']}, country={r['country']}, result={r['test_result']}")
        print("=" * 60 + "\n")

        update_excel_result(result_file_path, all_results)

        yield send_event('log', f'✅ 结果文件已生成: {result_filename}')

        # ============================================================
        # 打包截图
        # ============================================================
        yield send_event('log', '📦 正在打包截图...')
        zip_path = pack_screenshots()

        if zip_path and os.path.exists(zip_path):
            zip_size = os.path.getsize(zip_path) / 1024
            yield send_event('log', f'✅ 截图已打包: screenshots.zip ({zip_size:.1f} KB)')
            yield send_event('screenshots_ready', '/download_screenshots')
        else:
            yield send_event('warning', '⚠️ 没有截图可打包')

        # ============================================================
        # 汇总
        # ============================================================
        pass_count = sum(1 for r in all_results if r['test_result'] == 'PASS')
        fail_count = sum(1 for r in all_results if r['test_result'] == 'FAIL')
        error_count = sum(1 for r in all_results if r['test_result'] == 'ERROR')

        total_elapsed = (datetime.now() - start_time).total_seconds()

        complete_message = f'✅ 测试完成！PASS: {pass_count}, FAIL: {fail_count}, ERROR: {error_count}，总耗时 {total_elapsed:.1f} 秒'
        yield send_event('log', f'\n📊 {complete_message}')
        yield send_event('complete', complete_message)

        download_url = f"/download/{result_filename}"
        yield send_event('download', download_url)

    except Exception as e:
        yield send_event('error', f'❌ 执行失败: {str(e)}')
        import traceback
        yield send_event('error', traceback.format_exc())

# ============================================================
# 路由
# ============================================================
@app.route('/')
def index():
    return render_template('index.html')


@app.route('/download_template')
def download_template():
    """下载模板文件"""
    try:
        template_path = get_template_path()

        if not template_path or not os.path.exists(template_path):
            return jsonify({'error': f'模板文件 {TEMPLATE_FILE} 不存在，请放入 templates 目录'}), 404

        return send_file(
            template_path,
            as_attachment=True,
            download_name='url_data.xlsx',
            mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        )
    except Exception as e:
        return jsonify({'error': str(e)}), 500


@app.route('/upload', methods=['POST'])
def upload_file():
    """上传 Excel 并执行测试"""
    if 'file' not in request.files:
        return jsonify({'error': '没有上传文件'}), 400

    file = request.files['file']
    if file.filename == '':
        return jsonify({'error': '文件名为空'}), 400

    if not allowed_file(file.filename):
        return jsonify({'error': '不支持的文件格式，请上传 .xlsx 或 .xls 文件'}), 400

    try:
        filename = secure_filename(file.filename)
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        saved_filename = f"{timestamp}_{filename}"
        filepath = os.path.join(app.config['UPLOAD_FOLDER'], saved_filename)
        file.save(filepath)

        print(f"✅ 文件已保存: {filepath}")

        def sync_generator():
            loop = asyncio.new_event_loop()
            asyncio.set_event_loop(loop)
            try:
                async_gen = run_test_and_stream(filepath, filename)
                while True:
                    try:
                        item = loop.run_until_complete(async_gen.__anext__())
                        yield item
                    except StopAsyncIteration:
                        break
            finally:
                loop.close()

        return Response(
            stream_with_context(sync_generator()),
            mimetype='text/event-stream',
            headers={
                'Cache-Control': 'no-cache',
                'X-Accel-Buffering': 'no'
            }
        )

    except Exception as e:
        return jsonify({'error': str(e)}), 500


@app.route('/download/<filename>')
def download_result(filename):
    """下载结果文件"""
    try:
        filepath = os.path.join(app.config['RESULTS_FOLDER'], filename)
        if not os.path.exists(filepath):
            return jsonify({'error': '文件不存在'}), 404

        return send_file(
            filepath,
            as_attachment=True,
            download_name=filename,
            mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        )
    except Exception as e:
        return jsonify({'error': str(e)}), 500


# ============================================================
# 启动
# ============================================================
if __name__ == '__main__':
    template_path = get_template_path()
    if template_path:
        print(f"📄 模板文件已就绪: {template_path}")
    else:
        print(f"⚠️ 警告: 模板文件 {TEMPLATE_FILE} 不存在，请放入 templates 目录")

    print(f"📁 工作目录: {os.getcwd()}")
    print(f"📁 截图目录: {app.config['SCREENSHOTS_FOLDER']}")
    print(f"📁 上传目录: {app.config['UPLOAD_FOLDER']}")
    print(f"📁 结果目录: {app.config['RESULTS_FOLDER']}")
    print(f"📁 模板目录: {app.config['TEMPLATE_FOLDER']}")
    print(f"⚡ 并发数: {CAPTURE_CONCURRENCY}")
    print("🚀 启动 Flask 服务...")
    app.run(debug=True, host='0.0.0.0', port=5000)