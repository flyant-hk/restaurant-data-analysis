#!/usr/bin/env python
# coding: utf-8
"""
餐厅菜品销售数据分析脚本
============================
功能:
  1. 加载并合并 Excel 多 sheet 数据
  2. 数据清洗与预处理
  3. 多维度数据分析（菜品、订单、时间）
  4. 可视化并保存图表
  5. 输出结构化日志与分析结论

用法:
  python cooking_analysis.py
"""

import pandas as pd
import numpy as np
import matplotlib
matplotlib.use('Agg')  # 非交互式后端，适合脚本环境
import matplotlib.pyplot as plt
import logging
import os
from datetime import datetime

# ==================== 配置区 ====================
FILE_PATH = 'meal_order_detail.xlsx'
OUTPUT_DIR = 'output_charts'
TOP_N = 10
LOG_LEVEL = logging.INFO

# 中文字体配置
plt.rcParams['font.sans-serif'] = ['SimHei', 'DejaVu Sans']
plt.rcParams['axes.unicode_minus'] = False
plt.rcParams['figure.figsize'] = (12, 6)

# ==================== 日志配置 ====================
os.makedirs(OUTPUT_DIR, exist_ok=True)

logging.basicConfig(
    level=LOG_LEVEL,
    format='%(asctime)s - %(levelname)s - %(message)s',
    handlers=[
        logging.FileHandler(os.path.join(OUTPUT_DIR, 'analysis.log'), encoding='utf-8'),
        logging.StreamHandler()
    ]
)
logger = logging.getLogger(__name__)


# ==================== 数据加载 ====================
def load_data(file_path: str) -> pd.DataFrame:
    """加载 Excel 数据，支持多 sheet 自动合并"""
    logger.info(f"开始加载数据: {file_path}")
    try:
        excel = pd.ExcelFile(file_path)
        sheet_names = excel.sheet_names
        logger.info(f"检测到 sheet: {sheet_names}")

        if len(sheet_names) == 1:
            data = pd.read_excel(file_path, sheet_name=sheet_names[0])
        else:
            dfs = [pd.read_excel(file_path, sheet_name=s) for s in sheet_names]
            data = pd.concat(dfs, axis=0, ignore_index=True)
            logger.info(f"合并 {len(sheet_names)} 个 sheet，共 {len(data)} 行")

        logger.info(f"数据加载完成，原始形状: {data.shape}")
        return data
    except Exception as e:
        logger.error(f"数据加载失败: {e}")
        raise


# ==================== 数据清洗 ====================
def clean_data(data: pd.DataFrame) -> pd.DataFrame:
    """数据清洗与预处理"""
    logger.info("开始数据清洗...")

    # 记录清洗前信息
    original_shape = data.shape
    logger.info(f"清洗前: {original_shape}")

    # 1. 删除全为空值的列
    na_counts = data.isnull().sum()
    all_na_cols = na_counts[na_counts == len(data)].index.tolist()
    if all_na_cols:
        logger.info(f"删除全空列: {all_na_cols}")
        data = data.drop(columns=all_na_cols)

    # 2. 处理时间字段（Excel 序列号转 datetime）
    if 'place_order_time' in data.columns:
        # 判断是否为数值型（Excel 序列号）
        if pd.api.types.is_numeric_dtype(data['place_order_time']):
            logger.info("检测到 Excel 日期序列号，正在转换...")
            data['place_order_time'] = pd.to_datetime(
                '1899-12-30'
            ) + pd.to_timedelta(data['place_order_time'], unit='D')
        else:
            data['place_order_time'] = pd.to_datetime(data['place_order_time'])

        # 提取时间维度
        data['hour'] = data['place_order_time'].dt.hour
        data['day'] = data['place_order_time'].dt.day
        data['weekday'] = data['place_order_time'].dt.weekday + 1  # 周一=1
        data['weekday_name'] = data['place_order_time'].dt.day_name(locale='zh_CN')

        logger.info(f"时间字段处理完成，日期范围: "
                     f"{data['place_order_time'].min()} ~ {data['place_order_time'].max()}")

    # 3. 计算单项菜品总价
    if 'counts' in data.columns and 'amounts' in data.columns:
        data['total_amounts'] = data['counts'] * data['amounts']
        logger.info("新增字段: total_amounts (counts * amounts)")

    logger.info(f"清洗完成，最终形状: {data.shape}")
    return data


# ==================== 分析函数 ====================
def analyze_dishes(data: pd.DataFrame) -> dict:
    """菜品维度分析"""
    logger.info("=" * 60)
    logger.info("【菜品维度分析】")

    results = {}

    # 1. 菜品平均价格
    avg_price = round(data['amounts'].mean(), 2)
    logger.info(f"所有菜品平均价格: ¥{avg_price}")
    results['avg_price'] = avg_price

    # 2. 菜品销量 TOP N（按 counts 汇总）
    dish_sales = data.groupby('dishes_name')['counts'].sum().sort_values(ascending=False)
    top_dishes = dish_sales.head(TOP_N)
    logger.info(f"菜品销量 TOP{TOP_N}:\n{top_dishes}")
    results['top_dishes'] = top_dishes

    return results


def analyze_orders(data: pd.DataFrame) -> dict:
    """订单维度分析"""
    logger.info("=" * 60)
    logger.info("【订单维度分析】")

    results = {}

    # 按订单聚合
    order_group = data.groupby('order_id').agg({
        'counts': 'sum',
        'total_amounts': 'sum',
        'dishes_name': 'nunique'  # 菜品种类数
    }).reset_index()
    order_group.columns = ['order_id', 'total_counts', 'total_amounts', 'dish_types']

    # 1. 订单点菜总数 TOP N
    top_by_counts = order_group.sort_values('total_counts', ascending=False).head(TOP_N)
    logger.info(f"订单点菜总数 TOP{TOP_N}:\n{top_by_counts[['order_id', 'total_counts']]}")
    results['top_by_counts'] = top_by_counts

    # 2. 订单菜品种类数 TOP N
    top_by_types = order_group.sort_values('dish_types', ascending=False).head(TOP_N)
    logger.info(f"订单菜品种类数 TOP{TOP_N}:\n{top_by_types[['order_id', 'dish_types']]}")
    results['top_by_types'] = top_by_types

    # 5. 订单平均消费金额 TOP N（客单价 = 总金额 / 菜品总数）
    order_group['avg_price_per_dish'] = order_group['total_amounts'] / order_group['total_counts']
    top_by_avg = order_group.sort_values('avg_price_per_dish', ascending=False).head(TOP_N)
    logger.info(f"订单平均客单价 TOP{TOP_N}:\n{top_by_avg[['order_id', 'avg_price_per_dish']]}")
    results['top_by_avg'] = top_by_avg

    return results


def analyze_time(data: pd.DataFrame) -> dict:
    """时间维度分析"""
    logger.info("=" * 60)
    logger.info("【时间维度分析】")

    results = {}

    # 1. 按小时统计
    hourly = data.groupby('hour').agg({'counts': 'sum', 'total_amounts': 'sum'})
    logger.info(f"高峰时段: {hourly['counts'].idxmax()}点, 销量: {hourly['counts'].max()}")
    results['hourly'] = hourly

    # 2. 按日期统计
    daily = data.groupby('day').agg({'counts': 'sum', 'total_amounts': 'sum'})
    logger.info(f"高峰日期: {daily['counts'].idxmax()}日, 销量: {daily['counts'].max()}")
    results['daily'] = daily

    # 3. 按星期统计
    weekly = data.groupby('weekday').agg({'counts': 'sum', 'total_amounts': 'sum'})
    logger.info(f"高峰星期: 周{weekly['counts'].idxmax()}, 销量: {weekly['counts'].max()}")
    results['weekly'] = weekly

    return results


# ==================== 可视化 ====================
def save_bar_chart(series: pd.Series, title: str, xlabel: str, ylabel: str,
                   filename: str, rotation: int = 45):
    """通用柱状图保存"""
    plt.figure(figsize=(12, 6))
    series.plot(kind='bar', color='steelblue', edgecolor='black')
    for i, v in enumerate(series.values):
        plt.text(i, v * 1.01, f'{v:.0f}', ha='center', va='bottom', fontsize=10)
    plt.title(title, fontsize=16, fontweight='bold')
    plt.xlabel(xlabel, fontsize=12)
    plt.ylabel(ylabel, fontsize=12)
    plt.xticks(rotation=rotation)
    plt.tight_layout()
    filepath = os.path.join(OUTPUT_DIR, filename)
    plt.savefig(filepath, dpi=150, bbox_inches='tight')
    plt.close()
    logger.info(f"图表已保存: {filepath}")


def save_line_chart(df: pd.DataFrame, y_cols: list, title: str, xlabel: str, ylabel: str,
                     filename: str):
    """通用折线图保存"""
    plt.figure(figsize=(12, 6))
    for col in y_cols:
        plt.plot(df.index, df[col], marker='o', label=col)
    plt.title(title, fontsize=16, fontweight='bold')
    plt.xlabel(xlabel, fontsize=12)
    plt.ylabel(ylabel, fontsize=12)
    plt.legend()
    plt.grid(True, alpha=0.3)
    plt.tight_layout()
    filepath = os.path.join(OUTPUT_DIR, filename)
    plt.savefig(filepath, dpi=150, bbox_inches='tight')
    plt.close()
    logger.info(f"图表已保存: {filepath}")


def visualize_all(data: pd.DataFrame, dish_results: dict, order_results: dict, time_results: dict):
    """生成所有可视化图表"""
    logger.info("=" * 60)
    logger.info("开始生成可视化图表...")

    # 1. 菜品销量 TOP N
    save_bar_chart(
        dish_results['top_dishes'],
        title=f'菜品销量 TOP{TOP_N}',
        xlabel='菜品名称', ylabel='卖出数量',
        filename='dishes_sales_top10.png',
        rotation=45
    )

    # 2. 订单点菜总数 TOP N
    save_bar_chart(
        order_results['top_by_counts'].set_index('order_id')['total_counts'],
        title=f'订单点菜总数 TOP{TOP_N}',
        xlabel='订单ID', ylabel='点菜总数',
        filename='orders_total_counts_top10.png',
        rotation=0
    )

    # 3. 订单菜品种类数 TOP N
    save_bar_chart(
        order_results['top_by_types'].set_index('order_id')['dish_types'],
        title=f'订单菜品种类数 TOP{TOP_N}',
        xlabel='订单ID', ylabel='菜品种类数',
        filename='orders_dish_types_top10.png',
        rotation=0
    )

    # 4. 订单客单价 TOP N
    save_bar_chart(
        order_results['top_by_avg'].set_index('order_id')['avg_price_per_dish'],
        title=f'订单平均客单价 TOP{TOP_N}',
        xlabel='订单ID', ylabel='平均客单价(元)',
        filename='orders_avg_price_top10.png',
        rotation=0
    )

    # 5. 小时销量与销售额
    save_line_chart(
        time_results['hourly'],
        y_cols=['counts', 'total_amounts'],
        title='各时段销量与销售额',
        xlabel='小时', ylabel='数量/金额',
        filename='hourly_sales.png'
    )

    # 6. 日期销量与销售额
    save_line_chart(
        time_results['daily'],
        y_cols=['counts', 'total_amounts'],
        title='各日期销量与销售额',
        xlabel='日期', ylabel='数量/金额',
        filename='daily_sales.png'
    )

    # 7. 星期销量与销售额
    save_line_chart(
        time_results['weekly'],
        y_cols=['counts', 'total_amounts'],
        title='各星期销量与销售额',
        xlabel='星期', ylabel='数量/金额',
        filename='weekly_sales.png'
    )

    logger.info("所有图表生成完毕！")


# ==================== 主函数 ====================
def main():
    """主分析流程"""
    logger.info("=" * 60)
    logger.info("餐厅菜品销售数据分析 - 开始执行")
    logger.info(f"执行时间: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    logger.info("=" * 60)

    try:
        # 1. 加载数据
        data = load_data(FILE_PATH)

        # 2. 数据清洗
        data = clean_data(data)

        # 3. 数据分析
        dish_results = analyze_dishes(data)
        order_results = analyze_orders(data)
        time_results = analyze_time(data)

        # 4. 可视化
        visualize_all(data, dish_results, order_results, time_results)

        # 5. 总结
        logger.info("=" * 60)
        logger.info("📊 分析总结:")
        logger.info(f"  • 总订单数: {data['order_id'].nunique()}")
        logger.info(f"  • 总菜品数: {data['dishes_name'].nunique()}")
        logger.info(f"  • 总销量: {data['counts'].sum()} 份")
        logger.info(f"  • 总销售额: ¥{data['total_amounts'].sum():,.2f}")
        logger.info(f"  • 菜品平均价格: ¥{dish_results['avg_price']}")
        logger.info(f"  • 最畅销菜品: {dish_results['top_dishes'].index[0]} "
                     f"({dish_results['top_dishes'].values[0]:.0f}份)")
        logger.info("=" * 60)
        logger.info("✅ 分析完成！所有结果已保存到 output_charts/ 目录")
        logger.info("=" * 60)

    except Exception as e:
        logger.error(f"分析过程中发生错误: {e}", exc_info=True)
        raise


if __name__ == '__main__':
    main()