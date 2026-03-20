# -*- coding: utf-8 -*-
"""
物流配送数据生成脚本
用于生成示例测试数据，模拟真实物流场景
"""

import pandas as pd
import numpy as np
from datetime import datetime, timedelta
import random

# 设置随机种子，保证数据可复现
np.random.seed(42)
random.seed(42)

# 配置参数
NUM_ORDERS = 500  # 生成订单数量
REGIONS = ['朝阳区', '海淀区', '丰台区', '通州区', '昌平区', '大兴区', '顺义区']
BRANCHES = ['网点A', '网点B', '网点C', '网点D', '网点E']
COURIER_IDS = [f'C{str(i).zfill(3)}' for i in range(1, 21)]  # 20个配送员


def generate_order_time(start_date, end_date):
    """生成随机下单时间"""
    time_between = end_date - start_date
    days_between = time_between.days
    random_days = random.randrange(days_between)
    random_hours = random.randint(8, 20)  # 工作时间 8:00-20:00
    random_minutes = random.randint(0, 59)
    return start_date + timedelta(days=random_days, hours=random_hours, minutes=random_minutes)


def generate_delivery_data():
    """生成配送数据"""
    data = []
    start_date = datetime(2024, 1, 1)
    end_date = datetime(2024, 3, 31)
    
    for i in range(NUM_ORDERS):
        # 基础信息
        order_id = f'ORD{str(i+1).zfill(6)}'
        courier_id = random.choice(COURIER_IDS)
        branch = random.choice(BRANCHES)
        region = random.choice(REGIONS)
        
        # 时间信息
        order_time = generate_order_time(start_date, end_date)
        
        # 取件时间（下单后30分钟-4小时）
        pickup_delay = timedelta(minutes=random.randint(30, 240))
        pickup_time = order_time + pickup_delay
        
        # 配送距离（1-50公里）
        distance = round(random.uniform(1, 50), 2)
        
        # 配送时长（根据距离和区域拥堵情况）
        # 基础时长 + 距离因素 + 随机因素
        base_time = 1  # 基础1小时
        distance_factor = distance * 0.15  # 每公里约9分钟
        congestion_factor = random.uniform(0.5, 2.0)  # 拥堵系数
        delivery_hours = base_time + distance_factor * congestion_factor
        delivery_duration = timedelta(hours=delivery_hours)
        
        complete_time = pickup_time + delivery_duration
        
        # 是否超时（超过24小时算超时，约5%概率）
        total_duration = complete_time - order_time
        is_overtime = total_duration > timedelta(hours=24)
        
        # 配送费用（基础费5元 + 距离费 + 时效费）
        base_fee = 5
        distance_fee = distance * 1.5
        urgency_fee = random.uniform(0, 10)
        delivery_fee = round(base_fee + distance_fee + urgency_fee, 2)
        
        # 客户评分（1-5分，大部分在3-5分之间）
        # 超时订单评分偏低
        if is_overtime:
            rating = random.choices([1, 2, 3, 4, 5], weights=[10, 20, 40, 20, 10])[0]
        else:
            rating = random.choices([1, 2, 3, 4, 5], weights=[2, 5, 15, 40, 38])[0]
        
        # 随机设置一些缺失值（约3%的评分缺失）
        if random.random() < 0.03:
            rating = np.nan
        
        # 随机设置一些异常值（约1%的距离异常）
        if random.random() < 0.01:
            distance = random.choice([-5, 0, -0.5])  # 异常距离
        
        data.append({
            '运单号': order_id,
            '配送员ID': courier_id,
            '出发网点': branch,
            '目的区域': region,
            '下单时间': order_time,
            '取件时间': pickup_time,
            '配送完成时间': complete_time,
            '配送距离': distance,
            '配送费用': delivery_fee,
            '是否超时': '是' if is_overtime else '否',
            '客户评分': rating
        })
    
    return pd.DataFrame(data)


def add_duplicates_and_issues(df):
    """添加一些重复数据和格式问题，用于测试清洗功能"""
    # 复制5条数据作为重复
    duplicates = df.head(5).copy()
    
    # 修改部分超时标记格式（将布尔值转为字符串的1/0）
    df = df.copy()
    mask = df.index.isin(range(10, 16))
    df.loc[mask, '是否超时'] = df.loc[mask, '是否超时'].map({'是': '1', '否': '0'})
    
    # 合并数据
    df_with_duplicates = pd.concat([df, duplicates], ignore_index=True)
    
    return df_with_duplicates


def main():
    """主函数：生成并保存示例数据"""
    print("=" * 60)
    print("正在生成物流配送示例数据...")
    print("=" * 60)
    
    # 生成数据
    df = generate_delivery_data()
    print(f"✓ 已生成 {len(df)} 条基础订单数据")
    
    # 添加重复数据和格式问题
    df = add_duplicates_and_issues(df)
    print(f"✓ 添加测试数据后共 {len(df)} 条记录（含重复）")
    
    # 确保数据目录存在
    import os
    os.makedirs('data', exist_ok=True)
    
    # 保存为Excel
    output_path = 'data/sample_delivery_data.xlsx'
    df.to_excel(output_path, index=False, engine='openpyxl')
    print(f"✓ 数据已保存至: {output_path}")
    
    # 显示数据统计
    print("\n" + "=" * 60)
    print("数据预览（前5行）：")
    print("=" * 60)
    print(df.head().to_string())
    
    print("\n" + "=" * 60)
    print("数据统计：")
    print("=" * 60)
    print(f"总记录数: {len(df)}")
    print(f"配送员数量: {df['配送员ID'].nunique()}")
    print(f"目的区域: {df['目的区域'].nunique()} 个")
    print(f"出发网点: {df['出发网点'].nunique()} 个")
    print(f"超时订单: {(df['是否超时'] == '是').sum()} 单")
    print(f"评分缺失: {df['客户评分'].isna().sum()} 条")
    print(f"异常距离(≤0): {(df['配送距离'] <= 0).sum()} 条")
    
    print("\n" + "=" * 60)
    print("示例数据生成完成！")
    print("=" * 60)


if __name__ == '__main__':
    main()
