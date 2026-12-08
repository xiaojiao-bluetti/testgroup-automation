# # encoding: utf-8

"""
@Author: xiaojiao
@Date: 2026/08/31
@Description: 读取Excel中的链接拼接成完整链接
"""

import pandas as pd
from pathlib import Path


class ReadExcelUrl:
    """读取Excel中的测试链接并拼接完整URL"""

    def __init__(self, excel_path: str = None):
        """
        初始化
        Args:
            excel_path: Excel文件路径，默认当前目录下的 url_data.xlsx
        """
        if excel_path is None:
            current_dir = Path(__file__).parent
            self.excel_path = current_dir / "url_data.xlsx"
        else:
            self.excel_path = Path(excel_path)
        self.df = None

    def parse_row(self, row: dict) -> dict:
        """
        解析单行数据，返回拼接好的URL

        Args:
            row: 表格中的一行数据

        Returns:
            dict: 包含 country, pre_url, on_url
        """
        # 获取原始数据
        country = row.get('country', '').strip()
        base_url = row.get('url', '').strip()
        pre_url_id = row.get('pre_url_id', '').strip()
        url_id = row.get('url_id', '').strip()
        page_url = row.get('page_url', '').strip()

        # ============================================================
        # 拼接预发布环境 URL: {base_url}{page_url}?{pre_url_id}
        # ============================================================
        pre_url = self._build_url(base_url, page_url, pre_url_id)

        # ============================================================
        # 拼接线上环境 URL: {base_url}{page_url}?{url_id}
        # ============================================================
        on_url = self._build_url(base_url, page_url, url_id)

        return {
            'country': country,
            'pre_url': pre_url,
            'on_url': on_url,
        }

    def _build_url(self, base_url: str, page_url: str, params: str) -> str:
        """
        拼接完整URL
        """
        if not base_url:
            return ""

        # 确保 base_url 不以 / 结尾
        base_url = base_url.rstrip('/')

        # 构建完整URL
        full_url = base_url

        # 添加 page_url
        if page_url:
            # 确保 page_url 以 / 开头
            if not page_url.startswith('/'):
                page_url = '/' + page_url
            full_url += page_url

        # 添加查询参数
        if params:
            # 检查是否已有查询参数
            if '?' in full_url:
                full_url += '&' + params
            else:
                full_url += '?' + params

        return full_url

    def read_excel_data(self):
        """
        读取Excel数据并拼接所有URL

        Returns:
            list: 包含所有行解析结果的列表
        """
        # ============================================================
        # 1. 检查文件是否存在
        # ============================================================
        if not self.excel_path.exists():
            print(f"❌ 文件不存在: {self.excel_path}")
            return []

        # ============================================================
        # 2. 读取Excel
        # ============================================================
        try:
            df = pd.read_excel(self.excel_path)
            # print(f"✅ 成功读取Excel: {self.excel_path}")
        except Exception as e:
            print(f"❌ 读取Excel失败: {e}")
            return []

        # ============================================================
        # 3. 检查是否为空
        # ============================================================
        if df.empty:
            # print(f"⚠️ Excel文件为空，没有数据")
            return []

        # ============================================================
        # 4. 遍历每一行，拼接URL
        # ============================================================
        results = []


        for index, row in df.iterrows():
            # 解析当前行
            parsed = self.parse_row(row)


            results.append(parsed)


        self.df = df
        return results

    def get_urls_by_country(self, country: str) -> dict:
        """
        根据国家代码获取对应的URL

        Args:
            country: 国家代码，如 'CL'

        Returns:
            dict: 包含 pre_url 和 on_url
        """
        if self.df is None:
            print("⚠️ 请先调用 read_excel_data() 读取数据")
            return {}

        row = self.df[self.df['country'] == country]
        if row.empty:
            print(f"⚠️ 未找到国家: {country}")
            return {}

        return self.parse_row(row.iloc[0])




