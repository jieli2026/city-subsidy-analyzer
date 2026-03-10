#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
城市补贴周边省份筛选工具 - Web版后端
"""

from flask import Flask, render_template, request, jsonify, send_file
import requests
import json
import time
import io
from datetime import datetime
from typing import Dict, List, Tuple, Optional
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side

app = Flask(__name__)

# ============ 配置区域 ============
AMAP_API_KEY = "80f65b8c3b7e7ec0fbc6567f7cf4b7f3"
DISTANCE_THRESHOLD = 1000 * 1000  # 1000 公里

# 高德地图 API 地址
AMAP_GEO_URL = "https://restapi.amap.com/v3/geocode/geo"
AMAP_DRIVING_URL = "https://restapi.amap.com/v3/direction/driving"

# 省会城市数据
PROVINCIAL_CAPITALS = {
    "北京市": "北京",
    "天津市": "天津",
    "河北省": "石家庄",
    "山西省": "太原",
    "内蒙古自治区": "呼和浩特",
    "辽宁省": "沈阳",
    "吉林省": "长春",
    "黑龙江省": "哈尔滨",
    "上海市": "上海",
    "江苏省": "南京",
    "浙江省": "杭州",
    "安徽省": "合肥",
    "福建省": "福州",
    "江西省": "南昌",
    "山东省": "济南",
    "河南省": "郑州",
    "湖北省": "武汉",
    "湖南省": "长沙",
    "广东省": "广州",
    "广西壮族自治区": "南宁",
    "海南省": "海口",
    "重庆市": "重庆",
    "四川省": "成都",
    "贵州省": "贵阳",
    "云南省": "昆明",
    "西藏自治区": "拉萨",
    "陕西省": "西安",
    "甘肃省": "兰州",
    "青海省": "西宁",
    "宁夏回族自治区": "银川",
    "新疆维吾尔自治区": "乌鲁木齐",
}

# 缓存城市经纬度
CITY_LOCATION_CACHE = {}


def get_city_location(city_name: str, api_key: str) -> Optional[str]:
    """获取城市的经纬度坐标"""
    if city_name in CITY_LOCATION_CACHE:
        return CITY_LOCATION_CACHE[city_name]

    params = {
        "key": api_key,
        "address": city_name,
        "city": city_name,
    }

    try:
        response = requests.get(AMAP_GEO_URL, params=params, timeout=10)
        response.raise_for_status()
        data = response.json()

        if data.get("status") != "1":
            return None

        geocodes = data.get("geocodes", [])
        if not geocodes:
            return None

        location = geocodes[0].get("location", "")
        if location:
            CITY_LOCATION_CACHE[city_name] = location
            return location

        return None

    except Exception:
        return None


def get_driving_distance(origin_location: str, dest_location: str, api_key: str) -> Tuple[float, float]:
    """获取两个地点之间的驾车距离和时长"""
    params = {
        "key": api_key,
        "origin": origin_location,
        "destination": dest_location,
        "extensions": "base",
        "strategy": 0,
    }

    try:
        response = requests.get(AMAP_DRIVING_URL, params=params, timeout=10)
        response.raise_for_status()
        data = response.json()

        if data.get("status") != "1":
            return -1, -1

        route = data.get("route", {})
        paths = route.get("paths", [])
        if not paths:
            return -1, -1

        first_path = paths[0]
        distance = float(first_path.get("distance", 0))
        duration = float(first_path.get("duration", 0))

        return distance, duration

    except Exception:
        return -1, -1


def format_distance(meters: float) -> str:
    """格式化距离显示"""
    km = meters / 1000
    return f"{km:.2f}"


def format_duration(seconds: float) -> str:
    """格式化时长显示"""
    hours = seconds / 3600
    return f"{hours:.2f}"


def analyze_city(target_city: str, distance_threshold: float):
    """分析指定城市周边省份"""
    # 获取目标城市的经纬度
    target_location = get_city_location(target_city, AMAP_API_KEY)
    if not target_location:
        return {"error": f"无法获取城市 {target_city} 的坐标"}

    results = []

    for province, capital in PROVINCIAL_CAPITALS.items():
        # 获取省会城市的经纬度
        capital_location = get_city_location(capital, AMAP_API_KEY)
        if not capital_location:
            continue

        # 获取驾车距离
        distance, duration = get_driving_distance(capital_location, target_location, AMAP_API_KEY)

        if distance > 0:
            results.append({
                "province": province,
                "capital": capital,
                "distance_meters": distance,
                "distance_km": float(format_distance(distance)),
                "duration_hours": float(format_duration(duration)),
                "qualified": distance <= distance_threshold,
            })

        # 避免频繁调用 API
        time.sleep(0.2)

    # 按距离排序
    results.sort(key=lambda x: x["distance_meters"])

    # 筛选符合条件的
    qualified_results = [r for r in results if r["qualified"]]

    return {
        "target_city": target_city,
        "distance_threshold_km": distance_threshold / 1000,
        "total_provinces": len(results),
        "qualified_count": len(qualified_results),
        "qualified_results": qualified_results,
        "all_results": results,
    }


def create_excel(data: dict) -> io.BytesIO:
    """创建Excel文件"""
    wb = Workbook()
    ws = wb.active
    ws.title = "周边省份分析"

    # 设置样式
    header_font = Font(name='微软雅黑', size=12, bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    header_alignment = Alignment(horizontal="center", vertical="center")

    title_font = Font(name='微软雅黑', size=14, bold=True)
    title_alignment = Alignment(horizontal="left", vertical="center")

    border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )

    # 写入标题信息
    ws.merge_cells('A1:F1')
    title_cell = ws['A1']
    title_cell.value = f"城市补贴周边省份分析报告 - {data['target_city']}"
    title_cell.font = title_font
    title_cell.alignment = title_alignment

    ws.merge_cells('A2:F2')
    info_cell = ws['A2']
    info_cell.value = f"生成时间: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')} | 距离阈值: {data['distance_threshold_km']}公里 | 符合条件: {data['qualified_count']}个省份"
    info_cell.alignment = Alignment(horizontal="left", vertical="center")

    # 写入表头
    headers = ["序号", "省份", "省会", "距离(公里)", "预计车程(小时)", "是否符合"]
    for col, header in enumerate(headers, 1):
        cell = ws.cell(row=4, column=col)
        cell.value = header
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_alignment
        cell.border = border

    # 写入数据
    for idx, result in enumerate(data['all_results'], 1):
        row = idx + 4
        ws.cell(row=row, column=1, value=idx)
        ws.cell(row=row, column=2, value=result['province'])
        ws.cell(row=row, column=3, value=result['capital'])
        ws.cell(row=row, column=4, value=result['distance_km'])
        ws.cell(row=row, column=5, value=result['duration_hours'])
        ws.cell(row=row, column=6, value="✓ 符合" if result['qualified'] else "✗ 超出")

        # 应用边框和对齐
        for col in range(1, 7):
            cell = ws.cell(row=row, column=col)
            cell.border = border
            cell.alignment = Alignment(horizontal="center", vertical="center")

            # 符合条件的行用绿色背景
            if result['qualified']:
                cell.fill = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")

    # 设置列宽
    ws.column_dimensions['A'].width = 8
    ws.column_dimensions['B'].width = 25
    ws.column_dimensions['C'].width = 15
    ws.column_dimensions['D'].width = 15
    ws.column_dimensions['E'].width = 18
    ws.column_dimensions['F'].width = 12

    # 保存到内存
    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return output


@app.route('/')
def index():
    """首页"""
    return render_template('index.html')


@app.route('/api/analyze', methods=['POST'])
def api_analyze():
    """分析API"""
    try:
        data = request.json
        target_city = data.get('city', '').strip()
        distance_threshold = float(data.get('distance', DISTANCE_THRESHOLD / 1000)) * 1000

        if not target_city:
            return jsonify({"error": "请输入城市名称"}), 400

        result = analyze_city(target_city, distance_threshold)

        if "error" in result:
            return jsonify(result), 400

        return jsonify(result)

    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route('/api/export', methods=['POST'])
def api_export():
    """导出Excel"""
    try:
        data = request.json

        # 创建Excel文件
        excel_file = create_excel(data)

        # 发送文件
        filename = f"{data['target_city']}_周边省份分析_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"

        return send_file(
            excel_file,
            mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
            as_attachment=True,
            download_name=filename
        )

    except Exception as e:
        return jsonify({"error": str(e)}), 500


if __name__ == '__main__':
    import os
    port = int(os.environ.get('PORT', 5000))
    print("=" * 60)
    print("城市补贴周边省份筛选工具 - Web版")
    print("=" * 60)
    print("服务启动成功！")
    print(f"请在浏览器中访问: http://127.0.0.1:{port}")
    print("=" * 60)
    app.run(debug=False, host='0.0.0.0', port=port)
