# -*- coding: utf-8 -*-
"""
签派员节油统计系统
支持自定义排除机场 + 签派员分析 + 节油量计算 + 基准值批量导入 + 基准值持久化
波音公式：每减少450公斤落地剩油，航线耗油减少0.5%
基准值来源：2025年匹配数据 或 批量导入
"""

import streamlit as st
import pandas as pd
import numpy as np
from io import BytesIO
import plotly.express as px
import plotly.graph_objects as go
import json
import os
import warnings
warnings.filterwarnings('ignore')

st.set_page_config(
    page_title="签派员节油统计系统",
    page_icon="⛽",
    layout="wide",
    initial_sidebar_state="expanded"
)

# ==================== 样式 ====================
st.markdown("""
<style>
.main-header {
    background: linear-gradient(135deg, #1f3b4c 0%, #2c5a6e 100%);
    padding: 1.5rem;
    border-radius: 15px;
    color: white;
    text-align: center;
    margin-bottom: 1.5rem;
}
.metric-card {
    background: white;
    padding: 1rem;
    border-radius: 12px;
    text-align: center;
    box-shadow: 0 2px 8px rgba(0,0,0,0.08);
}
.metric-value {
    font-size: 2rem;
    font-weight: bold;
    margin: 0.5rem 0;
}
.metric-label {
    font-size: 0.85rem;
    color: #666;
}
.sidebar-header {
    font-size: 1.2rem;
    font-weight: bold;
    margin-bottom: 1rem;
    padding-bottom: 0.5rem;
    border-bottom: 2px solid #ddd;
}
.fuel-saved {
    color: #28a745;
    font-weight: bold;
}
.fuel-wasted {
    color: #dc3545;
    font-weight: bold;
}
</style>
""", unsafe_allow_html=True)

# ==================== 常量 ====================
SETTINGS_FILE = "airport_settings.json"
BENCHMARK_FILE = "benchmark_values.json"
FUEL_SAVE_FACTOR = 0.005  # 节油比例 0.5%
WEIGHT_REDUCTION_BASE = 450  # 波音公式基准：每减少450公斤落地剩油

# ==================== Session State 初始化 ====================
if 'data_2025' not in st.session_state:
    st.session_state.data_2025 = None
if 'data_2026' not in st.session_state:
    st.session_state.data_2026 = None
if 'processed_data' not in st.session_state:
    st.session_state.processed_data = None
if 'dispatcher_stats' not in st.session_state:
    st.session_state.dispatcher_stats = None
if 'dispatcher_detail' not in st.session_state:
    st.session_state.dispatcher_detail = None
if 'dispatcher_fuel_stats' not in st.session_state:
    st.session_state.dispatcher_fuel_stats = None
if 'dispatcher_fuel_detail' not in st.session_state:
    st.session_state.dispatcher_fuel_detail = None
if 'add_value' not in st.session_state:
    st.session_state.add_value = 0.0
if 'fuel_price_per_ton' not in st.session_state:
    st.session_state.fuel_price_per_ton = 4500.0
if 'exclude_airports' not in st.session_state:
    st.session_state.exclude_airports = []
if 'all_airports' not in st.session_state:
    st.session_state.all_airports = []
if 'airport_stats' not in st.session_state:
    st.session_state.airport_stats = {}
if 'airport_search' not in st.session_state:
    st.session_state.airport_search = ""
if 'airport_selection' not in st.session_state:
    st.session_state.airport_selection = []
if 'benchmark_values' not in st.session_state:
    st.session_state.benchmark_values = {}  # 存储从文件导入的基准值
if 'achievement_calculated' not in st.session_state:
    st.session_state.achievement_calculated = False
if 'last_import_result' not in st.session_state:
    st.session_state.last_import_result = None
if 'route_filters' not in st.session_state:
    st.session_state.route_filters = {
        '机型': '',
        '起飞机场': '',
        '落地机场': '',
        '匹配状态': '全部',
        '达成': '全部'
    }

# ==================== 辅助函数 ====================
def get_fuel_price_per_kg():
    return st.session_state.fuel_price_per_ton / 1000

# ==================== 基准值持久化管理 ====================
def load_benchmark_values():
    """从文件加载基准值"""
    try:
        if os.path.exists(BENCHMARK_FILE):
            with open(BENCHMARK_FILE, 'r', encoding='utf-8') as f:
                saved_values = json.load(f)
                if isinstance(saved_values, dict):
                    return saved_values
        return {}
    except Exception as e:
        print(f"加载基准值失败: {e}")
        return {}

def save_benchmark_values():
    """保存基准值到文件"""
    try:
        with open(BENCHMARK_FILE, 'w', encoding='utf-8') as f:
            json.dump(st.session_state.benchmark_values, f, ensure_ascii=False, indent=2)
        return True
    except Exception as e:
        print(f"保存基准值失败: {e}")
        return False

def export_benchmark_values():
    """导出所有基准值到Excel"""
    if not st.session_state.benchmark_values:
        return None
    
    export_data = []
    for route_key, value in st.session_state.benchmark_values.items():
        parts = route_key.split('|')
        if len(parts) == 3:
            export_data.append({
                '机型': parts[0],
                '起飞机场': parts[1],
                '落地机场': parts[2],
                '基准值(KG)': value
            })
    
    if not export_data:
        return None
    
    export_df = pd.DataFrame(export_data)
    export_df = export_df.sort_values(['机型', '起飞机场', '落地机场']).reset_index(drop=True)
    return export_df

# ==================== 机场设置管理 ====================
def load_airport_settings():
    try:
        if os.path.exists(SETTINGS_FILE):
            with open(SETTINGS_FILE, 'r', encoding='utf-8') as f:
                settings = json.load(f)
                return settings.get('exclude_airports', [])
    except:
        pass
    return []

def save_airport_settings(exclude_airports):
    try:
        with open(SETTINGS_FILE, 'w', encoding='utf-8') as f:
            json.dump({'exclude_airports': exclude_airports}, f, ensure_ascii=False)
        return True
    except:
        return False

def extract_all_airports(df):
    if df is None:
        return []
    airports = set()
    if '起飞机场' in df.columns:
        airports.update(df['起飞机场'].dropna().unique())
    if '落地机场' in df.columns:
        airports.update(df['落地机场'].dropna().unique())
    return sorted(list(airports))

def get_airport_stats(df):
    stats = {}
    if df is not None:
        if '起飞机场' in df.columns:
            dep_counts = df['起飞机场'].value_counts().to_dict()
        else:
            dep_counts = {}
        if '落地机场' in df.columns:
            arr_counts = df['落地机场'].value_counts().to_dict()
        else:
            arr_counts = {}
        
        all_airports = set(dep_counts.keys()) | set(arr_counts.keys())
        for airport in all_airports:
            stats[airport] = {
                '作为起飞机场': dep_counts.get(airport, 0),
                '作为落地机场': arr_counts.get(airport, 0),
                '总出现次数': dep_counts.get(airport, 0) + arr_counts.get(airport, 0)
            }
    return stats

# ==================== 数据加载 ====================
def load_excel(uploaded_file):
    try:
        filename = uploaded_file.name.lower()
        if filename.endswith('.xlsx'):
            df = pd.read_excel(uploaded_file, engine='openpyxl')
        elif filename.endswith('.xls'):
            try:
                df = pd.read_excel(uploaded_file, engine='xlrd')
            except:
                df = pd.read_excel(uploaded_file)
        else:
            st.error("不支持的文件格式")
            return None
        
        core_cols = ['机型', '起飞机场', '落地机场', '计划落地剩油']
        missing_cols = [col for col in core_cols if col not in df.columns]
        if missing_cols:
            st.error(f"缺少必要列: {missing_cols}")
            return None
        
        return df
    except Exception as e:
        st.error(f"加载失败: {str(e)}")
        return None

def filter_flights(df, exclude_airports):
    df_filtered = df.copy()
    if '航班性质' in df_filtered.columns:
        df_filtered = df_filtered[~df_filtered['航班性质'].astype(str).str.contains('调机|本场训练', na=False)]
    if exclude_airports and '起飞机场' in df_filtered.columns and '落地机场' in df_filtered.columns:
        df_filtered = df_filtered[~df_filtered['起飞机场'].isin(exclude_airports)]
        df_filtered = df_filtered[~df_filtered['落地机场'].isin(exclude_airports)]
    if '计划落地剩油' in df_filtered.columns:
        df_filtered = df_filtered[df_filtered['计划落地剩油'].notna() & (df_filtered['计划落地剩油'] > 0)]
    return df_filtered

def calculate_route_stats(df, year):
    if df.empty:
        return pd.DataFrame()
    stats = df.groupby(['机型', '起飞机场', '落地机场']).agg(
        平均剩油=('计划落地剩油', 'mean'),
        航班次数=('计划落地剩油', 'count')
    ).reset_index()
    return stats

def compare_routes(stats_2025, stats_2026):
    """航线对比 - 只保留2026年有数据的航线"""
    if stats_2025.empty and stats_2026.empty:
        return pd.DataFrame()
    
    merged = pd.merge(stats_2026, stats_2025, on=['机型', '起飞机场', '落地机场'], how='left', suffixes=('_2026', '_2025'))
    merged['平均剩油_2025'] = merged['平均剩油_2025'].fillna(0)
    merged['航班次数_2025'] = merged['航班次数_2025'].fillna(0)
    merged['匹配状态'] = merged['平均剩油_2025'].apply(lambda x: '已匹配' if x > 0 else '未匹配')
    merged['route_key'] = merged.apply(lambda row: f"{row['机型']}|{row['起飞机场']}|{row['落地机场']}", axis=1)
    
    # 从导入的基准值中获取
    if st.session_state.benchmark_values:
        merged['导入基准值'] = merged['route_key'].map(st.session_state.benchmark_values).fillna(0)
    else:
        merged['导入基准值'] = 0.0
    
    merged['达成'] = '-'
    merged = merged.sort_values(by='匹配状态', ascending=False).reset_index(drop=True)
    merged.insert(0, '序号', range(1, len(merged) + 1))
    
    return merged

def calculate_achievement(data, add_value):
    """
    计算航线达成率
    基准值来源：已匹配用2025年数据，未匹配用导入的基准值
    未匹配且无导入基准值 → S26新开航线，不计入统计
    """
    if data is None or data.empty:
        return data
    
    df = data.copy()
    
    # 原始基准值（不含附加值）
    # 已匹配：使用2025年数据
    # 未匹配：使用导入的基准值
    df['原始基准值'] = df.apply(
        lambda row: row['平均剩油_2025'] if row['匹配状态'] == '已匹配' 
        else row['导入基准值'], axis=1
    )
    
    # 最终基准值 = 原始基准值 + 附加值
    df['基准值'] = df['原始基准值'] + add_value
    df['最终基准值'] = df['基准值']
    
    def check(row):
        if row['原始基准值'] <= 0:
            return 'S26新开航线'
        elif row['平均剩油_2026'] < row['基准值']:
            return '是'
        else:
            return '否'
    
    df['达成'] = df.apply(check, axis=1)
    st.session_state.achievement_calculated = True
    
    return df

def calculate_dispatcher_fuel_savings(df_2025, df_2026, add_value, exclude_airports, fuel_price_per_ton):
    """
    计算每个签派员的节油量统计
    基准值来源：已匹配用2025年数据，未匹配用导入的基准值
    新开航线：未匹配且无导入基准值 → 不计入统计
    """
    fuel_price_per_kg = fuel_price_per_ton / 1000
    
    if df_2025 is None or df_2026 is None:
        return pd.DataFrame(), pd.DataFrame()
    
    if '签派员' not in df_2025.columns or '签派员' not in df_2026.columns:
        st.warning("数据中缺少'签派员'列，无法进行签派员分析")
        return pd.DataFrame(), pd.DataFrame()
    
    has_fuel_consumption = '计划航线耗油' in df_2025.columns and '计划航线耗油' in df_2026.columns
    if not has_fuel_consumption:
        st.warning("数据中缺少'计划航线耗油'列，将使用估算值")
    
    df_2025_filtered = filter_flights(df_2025, exclude_airports)
    df_2026_filtered = filter_flights(df_2026, exclude_airports)
    
    if df_2025_filtered.empty or df_2026_filtered.empty:
        return pd.DataFrame(), pd.DataFrame()
    
    df_2025_filtered['route_key'] = df_2025_filtered.apply(
        lambda row: f"{row['机型']}|{row['起飞机场']}|{row['落地机场']}", axis=1
    )
    df_2026_filtered['route_key'] = df_2026_filtered.apply(
        lambda row: f"{row['机型']}|{row['起飞机场']}|{row['落地机场']}", axis=1
    )
    
    # 计算每条航线的原始基准值（2025年平均值）和平均航线耗油
    route_benchmark = df_2025_filtered.groupby('route_key').agg(
        原始基准值_2025=('计划落地剩油', 'mean'),
        平均航线耗油=('计划航线耗油', 'mean') if has_fuel_consumption else 0
    ).reset_index()
    
    # 计算每条航线的2026年数据
    route_2026 = df_2026_filtered.groupby(['route_key', '签派员']).agg(
        平均剩油_2026=('计划落地剩油', 'mean'),
        航班次数=('计划落地剩油', 'count'),
        总航线耗油=('计划航线耗油', 'sum') if has_fuel_consumption else 0,
        平均航线耗油_2026=('计划航线耗油', 'mean') if has_fuel_consumption else 0
    ).reset_index()
    
    merged = pd.merge(route_2026, route_benchmark, on='route_key', how='left')
    merged['原始基准值_2025'] = merged['原始基准值_2025'].fillna(0)
    merged['平均航线耗油'] = merged['平均航线耗油'].fillna(0)
    
    route_parts = merged['route_key'].str.split('|', expand=True)
    merged['机型'] = route_parts[0]
    merged['起飞机场'] = route_parts[1]
    merged['落地机场'] = route_parts[2]
    
    merged['匹配状态'] = merged['原始基准值_2025'].apply(lambda x: '已匹配' if x > 0 else '未匹配')
    merged['导入基准值'] = merged['route_key'].map(st.session_state.benchmark_values).fillna(0)
    
    # 原始基准值（不含附加值）
    # 已匹配：使用2025年数据
    # 未匹配：使用导入的基准值
    merged['原始基准值'] = merged.apply(
        lambda row: row['原始基准值_2025'] if row['匹配状态'] == '已匹配' 
        else row['导入基准值'], axis=1
    )
    
    # 最终基准值 = 原始基准值 + 附加值
    merged['基准值'] = merged['原始基准值'] + add_value
    
    # 步骤1：计算单班落地剩油节约量 = 基准值 - 实际剩油
    merged['单班落地剩油节约'] = merged['基准值'] - merged['平均剩油_2026']
    
    # 步骤2：计算节油比例 = (落地剩油节约 / 450) × 0.5%
    merged['节油比例'] = (merged['单班落地剩油节约'] / WEIGHT_REDUCTION_BASE) * FUEL_SAVE_FACTOR
    
    # 步骤3：计算单班节油量 = 计划航线耗油 × 节油比例
    merged['单班节油量'] = merged['平均航线耗油'] * merged['节油比例']
    
    # 步骤4：计算总节油量 = 单班节油量 × 航班次数
    merged['总节油量'] = merged['单班节油量'] * merged['航班次数']
    
    # 处理缺失的航线耗油数据
    if not has_fuel_consumption or (merged['平均航线耗油'] == 0).all():
        avg_fuel_by_type = {
            'B738': 2500, 'B737': 2300, 'A320': 2400, 'A321': 2600,
            'B788': 5500, 'B789': 5800, 'A330': 6000, 'A350': 5500
        }
        merged['平均航线耗油'] = merged['机型'].map(avg_fuel_by_type).fillna(2500)
        merged['单班节油量'] = merged['平均航线耗油'] * merged['节油比例']
        merged['总节油量'] = merged['单班节油量'] * merged['航班次数']
    elif (merged['平均航线耗油'] == 0).any():
        type_avg = merged[merged['平均航线耗油'] > 0].groupby('机型')['平均航线耗油'].mean()
        for idx in merged[merged['平均航线耗油'] == 0].index:
            aircraft = merged.loc[idx, '机型']
            if aircraft in type_avg.index:
                merged.loc[idx, '平均航线耗油'] = type_avg[aircraft]
            else:
                merged.loc[idx, '平均航线耗油'] = 2500
        merged['单班节油量'] = merged['平均航线耗油'] * merged['节油比例']
        merged['总节油量'] = merged['单班节油量'] * merged['航班次数']
    
    # 计算节油价值
    merged['节油价值'] = merged['总节油量'] * fuel_price_per_kg
    merged['节油百分比'] = merged['节油比例'] * 100
    
    # 达成率判断
    def check_achievement(row):
        if row['原始基准值'] <= 0:
            return 'S26新开航线'
        elif row['平均剩油_2026'] < row['基准值']:
            return '是'
        else:
            return '否'
    
    merged['达成'] = merged.apply(check_achievement, axis=1)
    
    # 计算总节油量时排除新开航线
    total_fuel_saving_all = merged[merged['原始基准值'] > 0]['总节油量'].sum()
    
    dispatcher_fuel_stats = merged.groupby('签派员').agg(
        总航班数=('航班次数', 'sum'),
        有效航班数=('达成', lambda x: ((x == '是') | (x == '否')).sum()),
        S26新开航线数=('达成', lambda x: (x == 'S26新开航线').sum()),
        总节油量=('总节油量', lambda x: x[merged.loc[x.index, '原始基准值'] > 0].sum()),
        总节油价值=('节油价值', lambda x: x[merged.loc[x.index, '原始基准值'] > 0].sum()),
        平均落地剩油节约=('单班落地剩油节约', lambda x: x[merged.loc[x.index, '原始基准值'] > 0].mean() if (merged.loc[x.index, '原始基准值'] > 0).any() else 0),
        平均剩油_2026=('平均剩油_2026', lambda x: x[merged.loc[x.index, '原始基准值'] > 0].mean() if (merged.loc[x.index, '原始基准值'] > 0).any() else 0),
        平均原始基准值=('原始基准值', lambda x: x[x > 0].mean() if (x > 0).any() else 0),
        平均基准值=('基准值', lambda x: x[merged.loc[x.index, '原始基准值'] > 0].mean() if (merged.loc[x.index, '原始基准值'] > 0).any() else 0),
        平均节油百分比=('节油百分比', lambda x: x[merged.loc[x.index, '原始基准值'] > 0].mean() if (merged.loc[x.index, '原始基准值'] > 0).any() else 0),
        平均航线耗油=('平均航线耗油', lambda x: x[merged.loc[x.index, '原始基准值'] > 0].mean() if (merged.loc[x.index, '原始基准值'] > 0).any() else 0),
        达成航班数=('达成', lambda x: (x == '是').sum())
    ).reset_index()
    
    dispatcher_fuel_stats['节油量占比'] = dispatcher_fuel_stats.apply(
        lambda row: row['总节油量'] / total_fuel_saving_all * 100 if total_fuel_saving_all != 0 else 0, axis=1
    )
    dispatcher_fuel_stats['达成率'] = dispatcher_fuel_stats.apply(
        lambda row: row['达成航班数'] / row['有效航班数'] * 100 if row['有效航班数'] > 0 else 0, axis=1
    )
    
    dispatcher_fuel_stats = dispatcher_fuel_stats.sort_values('总节油量', ascending=False).reset_index(drop=True)
    dispatcher_fuel_stats.insert(0, '节油排名', range(1, len(dispatcher_fuel_stats) + 1))
    
    rate_sorted = dispatcher_fuel_stats.sort_values('达成率', ascending=False).reset_index(drop=True)
    rate_sorted['达成率排名'] = range(1, len(rate_sorted) + 1)
    dispatcher_fuel_stats = pd.merge(dispatcher_fuel_stats, rate_sorted[['签派员', '达成率排名']], on='签派员', how='left')
    
    return dispatcher_fuel_stats, merged

def calculate_dispatcher_stats_from_original(df_2025, df_2026, add_value, exclude_airports):
    """计算每个签派员的达成率统计"""
    if df_2025 is None or df_2026 is None:
        return pd.DataFrame(), pd.DataFrame()
    
    if '签派员' not in df_2025.columns or '签派员' not in df_2026.columns:
        st.warning("数据中缺少'签派员'列，无法进行签派员分析")
        return pd.DataFrame(), pd.DataFrame()
    
    df_2025_filtered = filter_flights(df_2025, exclude_airports)
    df_2026_filtered = filter_flights(df_2026, exclude_airports)
    
    if df_2025_filtered.empty or df_2026_filtered.empty:
        return pd.DataFrame(), pd.DataFrame()
    
    df_2025_filtered['route_key'] = df_2025_filtered.apply(
        lambda row: f"{row['机型']}|{row['起飞机场']}|{row['落地机场']}", axis=1
    )
    df_2026_filtered['route_key'] = df_2026_filtered.apply(
        lambda row: f"{row['机型']}|{row['起飞机场']}|{row['落地机场']}", axis=1
    )
    
    route_benchmark = df_2025_filtered.groupby('route_key').agg(
        原始基准值_2025=('计划落地剩油', 'mean')
    ).reset_index()
    
    route_2026 = df_2026_filtered.groupby(['route_key', '签派员']).agg(
        平均剩油_2026=('计划落地剩油', 'mean'),
        航班次数=('计划落地剩油', 'count')
    ).reset_index()
    
    merged = pd.merge(route_2026, route_benchmark, on='route_key', how='left')
    merged['原始基准值_2025'] = merged['原始基准值_2025'].fillna(0)
    
    route_parts = merged['route_key'].str.split('|', expand=True)
    merged['机型'] = route_parts[0]
    merged['起飞机场'] = route_parts[1]
    merged['落地机场'] = route_parts[2]
    
    merged['匹配状态'] = merged['原始基准值_2025'].apply(lambda x: '已匹配' if x > 0 else '未匹配')
    merged['导入基准值'] = merged['route_key'].map(st.session_state.benchmark_values).fillna(0)
    
    # 原始基准值（不含附加值）
    merged['原始基准值'] = merged.apply(
        lambda row: row['原始基准值_2025'] if row['匹配状态'] == '已匹配' 
        else row['导入基准值'], axis=1
    )
    
    # 最终基准值 = 原始基准值 + 附加值
    merged['基准值'] = merged['原始基准值'] + add_value
    merged['最终基准值'] = merged['基准值']
    
    def check_achievement(row):
        if row['原始基准值'] <= 0:
            return 'S26新开航线'
        elif row['平均剩油_2026'] < row['基准值']:
            return '是'
        else:
            return '否'
    
    merged['达成'] = merged.apply(check_achievement, axis=1)
    
    merged['基准值来源'] = merged.apply(
        lambda row: '导入基准值' if row['匹配状态'] == '未匹配' and row['导入基准值'] > 0
        else '2025年数据' if row['匹配状态'] == '已匹配'
        else 'S26新开航线', axis=1
    )
    
    dispatcher_summary = merged.groupby('签派员').agg(
        总航班数=('航班次数', 'sum'),
        有效航班数=('达成', lambda x: ((x == '是') | (x == '否')).sum()),
        S26新开航线数=('达成', lambda x: (x == 'S26新开航线').sum()),
        达成航班数=('达成', lambda x: (x == '是').sum()),
        平均剩油_2026=('平均剩油_2026', lambda x: x[merged.loc[x.index, '原始基准值'] > 0].mean() if (merged.loc[x.index, '原始基准值'] > 0).any() else 0),
        平均原始基准值=('原始基准值', lambda x: x[x > 0].mean() if (x > 0).any() else 0),
        平均基准值=('基准值', lambda x: x[merged.loc[x.index, '原始基准值'] > 0].mean() if (merged.loc[x.index, '原始基准值'] > 0).any() else 0),
        导入基准值使用数=('基准值来源', lambda x: (x == '导入基准值').sum()),
        使用2025数据数=('基准值来源', lambda x: (x == '2025年数据').sum())
    ).reset_index()
    
    dispatcher_summary['达成率'] = dispatcher_summary.apply(
        lambda row: row['达成航班数'] / row['有效航班数'] * 100 if row['有效航班数'] > 0 else 0, axis=1
    )
    
    return dispatcher_summary, merged

# ==================== S26新开航线管理（批量导入基准值） ====================
def get_s26_new_routes():
    """获取S26新开航线（未匹配且无导入基准值）"""
    if st.session_state.processed_data is None:
        return pd.DataFrame()
    
    df = st.session_state.processed_data
    # 未匹配 且 导入基准值为0
    s26_new = df[(df['匹配状态'] == '未匹配') & (df['导入基准值'] <= 0)].copy()
    return s26_new

def export_s26_template():
    """导出S26新开航线模板"""
    if st.session_state.processed_data is None:
        st.warning("请先处理航线数据")
        return None
    
    s26_new = get_s26_new_routes()
    
    if s26_new.empty:
        st.info("没有S26新开航线，无需导出模板")
        return None
    
    export_df = s26_new[['机型', '起飞机场', '落地机场', '平均剩油_2026', '航班次数_2026']].copy()
    export_df.columns = ['机型', '起飞机场', '落地机场', '2026年平均剩油', '航班次数']
    export_df['建议基准值'] = export_df['2026年平均剩油'].apply(lambda x: max(int(x * 0.95), int(x - 200)))
    export_df['基准值(请填写)'] = 0.0
    
    export_df = export_df.sort_values(['机型', '起飞机场', '落地机场']).reset_index(drop=True)
    
    return export_df

def import_benchmark_from_file(uploaded_file):
    """从Excel文件导入基准值"""
    try:
        df_import = pd.read_excel(uploaded_file, engine='openpyxl')
        
        new_values = {}
        
        if all(col in df_import.columns for col in ['机型', '起飞机场', '落地机场']):
            benchmark_col = None
            for col in df_import.columns:
                if '基准' in str(col):
                    benchmark_col = col
                    break
            
            if benchmark_col is None:
                benchmark_col = df_import.columns[-1]
            
            for idx, row in df_import.iterrows():
                route_key = f"{row['机型']}|{row['起飞机场']}|{row['落地机场']}"
                benchmark_value = row[benchmark_col]
                if pd.notna(benchmark_value) and benchmark_value > 0:
                    new_values[route_key] = float(benchmark_value)
        
        else:
            return {'success': False, 'error': "文件格式错误，请确保包含'机型'、'起飞机场'、'落地机场'三列", 
                    'imported': 0, 'total_needed': 0, 'remaining': 0, 'remaining_routes': pd.DataFrame()}
        
        if not new_values:
            return {'success': False, 'error': "未找到有效的基准值数据，请确保基准值大于0",
                    'imported': 0, 'total_needed': 0, 'remaining': 0, 'remaining_routes': pd.DataFrame()}
        
        s26_before = get_s26_new_routes()
        total_needed = len(s26_before)
        
        imported_valid = 0
        for route_key in new_values.keys():
            if route_key in s26_before['route_key'].values:
                imported_valid += 1
        
        # 合并到现有基准值
        st.session_state.benchmark_values.update(new_values)
        save_benchmark_values()
        
        # 更新processed_data中的导入基准值
        if st.session_state.processed_data is not None:
            for route_key, value in new_values.items():
                mask = st.session_state.processed_data['route_key'] == route_key
                if mask.any():
                    st.session_state.processed_data.loc[mask, '导入基准值'] = value
        
        s26_after = get_s26_new_routes()
        remaining = len(s26_after)
        
        st.session_state.achievement_calculated = False
        
        return {
            'success': True,
            'imported': imported_valid,
            'total_needed': total_needed,
            'remaining': remaining,
            'remaining_routes': s26_after,
            'new_values_count': len(new_values)
        }
        
    except Exception as e:
        return {'success': False, 'error': str(e), 'imported': 0, 'total_needed': 0, 'remaining': 0, 'remaining_routes': pd.DataFrame()}

def s26_management_interface():
    """S26新开航线管理界面"""
    st.markdown("### 🆕 S26新开航线管理")
    st.markdown("**说明**：S26新开航线是指2026年新增、2025年无数据且未设置基准值的航线。")
    st.markdown("请为这些航线填写基准值后导入，使其纳入统计。")
    
    if st.session_state.processed_data is not None:
        s26_new = get_s26_new_routes()
        total_s26 = len(s26_new)
        total_matched = len(st.session_state.processed_data[st.session_state.processed_data['匹配状态'] == '已匹配'])
        # 未匹配但已有导入基准值的航线
        unmatched_with_benchmark = len(st.session_state.processed_data[(st.session_state.processed_data['匹配状态'] == '未匹配') & (st.session_state.processed_data['导入基准值'] > 0)])
        
        col1, col2, col3, col4 = st.columns(4)
        with col1:
            st.metric("总航线数", len(st.session_state.processed_data))
        with col2:
            st.metric("已匹配航线(有2025数据)", total_matched)
        with col3:
            st.metric("未匹配(已设基准值)", unmatched_with_benchmark)
        with col4:
            st.metric("S26新开航线(待设置)", total_s26, 
                     delta="已完成" if total_s26 == 0 else f"还需设置{total_s26}条",
                     delta_color="normal" if total_s26 == 0 else "off")
        
        if total_s26 == 0:
            st.success("🎉 没有S26新开航线，所有航线都已纳入统计！")
            return
    else:
        st.info("请先在侧边栏上传数据并点击「处理航线数据」")
        return
    
    st.markdown("---")
    
    with st.expander(f"📋 S26新开航线列表 ({total_s26}条)", expanded=False):
        s26_new = get_s26_new_routes()
        display_s26 = s26_new[['机型', '起飞机场', '落地机场', '平均剩油_2026', '航班次数_2026']].copy()
        display_s26.columns = ['机型', '起飞机场', '落地机场', '2026年平均剩油', '航班次数']
        st.dataframe(display_s26, use_container_width=True, hide_index=True)
    
    st.markdown("---")
    
    col1, col2 = st.columns(2)
    
    with col1:
        st.markdown("**📎 第一步：导出模板**")
        st.markdown("导出S26新开航线模板，填写基准值后导入")
        
        if st.button("📎 导出S26新开航线模板", use_container_width=True):
            export_df = export_s26_template()
            if export_df is not None and not export_df.empty:
                output = BytesIO()
                with pd.ExcelWriter(output, engine='openpyxl') as writer:
                    export_df.to_excel(writer, sheet_name='S26新开航线模板', index=False)
                    instructions = pd.DataFrame({
                        '说明': [
                            '【使用说明】',
                            '1. 此列表为S26新开航线（2025年无数据）',
                            '2. 请在"基准值(请填写)"列填写每条航线的基准值',
                            '3. 基准值应填写该航线计划落地剩油的合理目标值（单位：公斤）',
                            '4. 基准值必须大于0才能纳入统计',
                            '5. "建议基准值"列仅供参考，可根据实际情况调整',
                            '6. 填写完成后保存文件，然后使用右侧功能导入',
                            '',
                            '【基准值填写建议】',
                            '- 可以参考2026年的实际平均值适当下调5-10%',
                            '- 建议参考同机型同航段的历史优秀水平'
                        ]
                    })
                    instructions.to_excel(writer, sheet_name='填写说明', index=False, header=False)
                st.download_button(
                    label="下载模板文件",
                    data=output.getvalue(),
                    file_name="S26新开航线基准值模板.xlsx",
                    use_container_width=True
                )
            elif export_df is not None and export_df.empty:
                st.success("✅ 没有S26新开航线，无需导出模板")
    
    with col2:
        st.markdown("**📥 第二步：导入填写后的文件**")
        st.markdown("上传填写好基准值的Excel文件，将新开航线转为正常航线")
        
        uploaded_file = st.file_uploader("上传填写好的基准值文件", type=['xlsx', 'xls'], key="s26_import")
        
        if uploaded_file is not None:
            try:
                preview_df = pd.read_excel(uploaded_file, engine='openpyxl', nrows=5)
                st.caption("文件预览（前5行）：")
                st.dataframe(preview_df, use_container_width=True, hide_index=True)
            except:
                pass
            
            if st.button("✅ 确认导入基准值", type="primary", use_container_width=True):
                uploaded_file.seek(0)
                result = import_benchmark_from_file(uploaded_file)
                
                if result['success']:
                    st.session_state.last_import_result = result
                    st.success(f"✅ 成功导入 {result['imported']} 条基准值，已转为正常航线")
                    
                    if result['remaining'] > 0:
                        st.warning(f"⚠️ 还有 {result['remaining']} 条新开航线未设置基准值，请继续补充")
                        
                        remaining_df = result['remaining_routes'][['机型', '起飞机场', '落地机场', '平均剩油_2026', '航班次数_2026']].copy()
                        remaining_df.columns = ['机型', '起飞机场', '落地机场', '2026年平均剩油', '航班次数']
                        st.dataframe(remaining_df, use_container_width=True, hide_index=True)
                        
                        if st.button("📎 导出剩余新开航线模板（二次补充）", use_container_width=True):
                            remaining_export = result['remaining_routes'][['机型', '起飞机场', '落地机场', '平均剩油_2026', '航班次数_2026']].copy()
                            remaining_export.columns = ['机型', '起飞机场', '落地机场', '2026年平均剩油', '航班次数']
                            remaining_export['建议基准值'] = remaining_export['2026年平均剩油'].apply(lambda x: max(int(x * 0.95), int(x - 200)))
                            remaining_export['基准值(请填写)'] = 0.0
                            
                            output = BytesIO()
                            with pd.ExcelWriter(output, engine='openpyxl') as writer:
                                remaining_export.to_excel(writer, sheet_name='剩余新开航线补充模板', index=False)
                            st.download_button(
                                label="下载补充模板",
                                data=output.getvalue(),
                                file_name="剩余新开航线补充模板.xlsx",
                                use_container_width=True
                            )
                    else:
                        st.success("🎉 所有新开航线已设置基准值，已全部转为正常航线！")
                        st.balloons()
                    
                    st.rerun()
                else:
                    st.error(f"❌ 导入失败: {result['error']}")

def benchmark_persistence_interface():
    """基准值持久化管理界面"""
    st.markdown("### 💾 基准值持久化管理")
    st.markdown("将已设置的基准值保存下来，下次可以直接导入，无需重新设置。")
    
    col1, col2 = st.columns(2)
    
    with col1:
        if st.button("📤 导出所有基准值", use_container_width=True):
            export_df = export_benchmark_values()
            if export_df is not None and not export_df.empty:
                output = BytesIO()
                with pd.ExcelWriter(output, engine='openpyxl') as writer:
                    export_df.to_excel(writer, sheet_name='基准值列表', index=False)
                st.download_button(
                    label="下载基准值文件",
                    data=output.getvalue(),
                    file_name=f"基准值备份_{pd.Timestamp.now().strftime('%Y%m%d')}.xlsx",
                    use_container_width=True
                )
            else:
                st.info("暂无基准值数据")
    
    with col2:
        uploaded_benchmark = st.file_uploader("上传基准值文件", type=['xlsx', 'xls'], key="benchmark_import")
        if uploaded_benchmark is not None:
            if st.button("✅ 导入基准值（合并模式）", type="primary", use_container_width=True):
                # 重新实现导入逻辑
                try:
                    df_import = pd.read_excel(uploaded_benchmark, engine='openpyxl')
                    new_values = {}
                    for idx, row in df_import.iterrows():
                        if '机型' in df_import.columns and '起飞机场' in df_import.columns and '落地机场' in df_import.columns:
                            route_key = f"{row['机型']}|{row['起飞机场']}|{row['落地机场']}"
                            val_col = None
                            for col in df_import.columns:
                                if '基准' in str(col):
                                    val_col = col
                                    break
                            if val_col is None:
                                val_col = df_import.columns[-1]
                            value = row[val_col]
                            if pd.notna(value) and value > 0:
                                new_values[route_key] = float(value)
                    
                    if new_values:
                        st.session_state.benchmark_values.update(new_values)
                        save_benchmark_values()
                        if st.session_state.processed_data is not None:
                            for route_key, value in new_values.items():
                                mask = st.session_state.processed_data['route_key'] == route_key
                                if mask.any():
                                    st.session_state.processed_data.loc[mask, '导入基准值'] = value
                        st.success(f"✅ 成功导入 {len(new_values)} 条基准值")
                        st.rerun()
                    else:
                        st.error("未找到有效的基准值数据")
                except Exception as e:
                    st.error(f"导入失败: {e}")
    
    st.markdown("---")
    
    if st.session_state.benchmark_values:
        benchmark_count = len(st.session_state.benchmark_values)
        st.metric("已保存基准值数量", f"{benchmark_count} 条")
        
        preview_df = export_benchmark_values()
        if preview_df is not None:
            st.dataframe(preview_df.head(10), use_container_width=True, hide_index=True)
        
        if st.button("🗑️ 清空所有基准值", use_container_width=True):
            st.session_state.benchmark_values = {}
            save_benchmark_values()
            if st.session_state.processed_data is not None:
                st.session_state.processed_data['导入基准值'] = 0
            st.rerun()

def airport_manager():
    st.markdown('<div class="sidebar-header">✈️ 机场管理</div>', unsafe_allow_html=True)
    
    if st.session_state.exclude_airports:
        with st.expander(f"当前排除 ({len(st.session_state.exclude_airports)}个)", expanded=False):
            cols = st.columns(3)
            for i, ap in enumerate(st.session_state.exclude_airports[:30]):
                cols[i % 3].write(f"- {ap}")
            if len(st.session_state.exclude_airports) > 30:
                st.write(f"... 还有 {len(st.session_state.exclude_airports)-30} 个")
        
        if st.button("🗑️ 清空所有排除", use_container_width=True):
            st.session_state.exclude_airports = []
            st.session_state.airport_selection = []
            save_airport_settings([])
            st.rerun()
    
    col1, col2 = st.columns(2)
    with col1:
        if st.button("🔄 提取机场", use_container_width=True):
            all_airports = set()
            if st.session_state.data_2025 is not None:
                all_airports.update(extract_all_airports(st.session_state.data_2025))
            if st.session_state.data_2026 is not None:
                all_airports.update(extract_all_airports(st.session_state.data_2026))
            
            st.session_state.all_airports = sorted(list(all_airports))
            st.session_state.airport_selection = [ap for ap in st.session_state.all_airports if ap in st.session_state.exclude_airports]
            
            if st.session_state.all_airports:
                st.success(f"✅ 已提取 {len(st.session_state.all_airports)} 个机场")
            else:
                st.warning("请先上传数据")
            st.rerun()
    
    with col2:
        if st.button("📊 机场统计", use_container_width=True):
            if st.session_state.airport_stats:
                stats_df = pd.DataFrame(st.session_state.airport_stats).T
                stats_df = stats_df.sort_values('总出现次数', ascending=False).head(15)
                st.dataframe(stats_df, use_container_width=True)
    
    if st.session_state.all_airports:
        st.write("---")
        st.write("**选择要排除的机场：**")
        
        search = st.text_input(
            "🔍 搜索机场", 
            value=st.session_state.airport_search,
            placeholder="输入机场代码...",
            key="airport_search_input",
            on_change=lambda: setattr(st.session_state, 'airport_search', st.session_state.airport_search_input)
        )
        
        filtered_airports = st.session_state.all_airports
        if st.session_state.airport_search:
            filtered_airports = [ap for ap in filtered_airports if st.session_state.airport_search.upper() in ap.upper()]
        
        col_a, col_b, col_c = st.columns(3)
        with col_a:
            if st.button("✅ 全选当前列表", use_container_width=True):
                new_exclude = list(set(st.session_state.exclude_airports + filtered_airports))
                st.session_state.exclude_airports = new_exclude
                st.session_state.airport_selection = new_exclude
                save_airport_settings(new_exclude)
                st.rerun()
        with col_b:
            if st.button("❌ 清空当前列表", use_container_width=True):
                new_exclude = [ap for ap in st.session_state.exclude_airports if ap not in filtered_airports]
                st.session_state.exclude_airports = new_exclude
                st.session_state.airport_selection = new_exclude
                save_airport_settings(new_exclude)
                st.rerun()
        with col_c:
            if st.button("🔄 重置全部", use_container_width=True):
                st.session_state.exclude_airports = []
                st.session_state.airport_selection = []
                save_airport_settings([])
                st.rerun()
        
        with st.container():
            st.caption(f"共 {len(filtered_airports)} 个机场")
            
            selected = st.multiselect(
                "勾选要排除的机场",
                options=filtered_airports,
                default=st.session_state.airport_selection,
                key="airport_multiselect"
            )
        
        if set(selected) != set(st.session_state.exclude_airports):
            st.session_state.exclude_airports = selected
            st.session_state.airport_selection = selected
            save_airport_settings(selected)

def route_filter_interface(df):
    st.markdown("### 🔍 数据筛选")
    
    aircraft_types = ['全部'] + sorted(df['机型'].unique().tolist())
    departure_airports = ['全部'] + sorted(df['起飞机场'].unique().tolist())
    arrival_airports = ['全部'] + sorted(df['落地机场'].unique().tolist())
    match_statuses = ['全部', '已匹配', '未匹配']
    achievement_statuses = ['全部', '是', '否', 'S26新开航线']
    
    col1, col2, col3, col4, col5 = st.columns(5)
    
    with col1:
        selected_aircraft = st.selectbox(
            "机型筛选",
            options=aircraft_types,
            index=aircraft_types.index(st.session_state.route_filters['机型']) if st.session_state.route_filters['机型'] in aircraft_types else 0,
            key="filter_aircraft"
        )
        st.session_state.route_filters['机型'] = selected_aircraft
    
    with col2:
        selected_dep = st.selectbox(
            "起飞机场筛选",
            options=departure_airports,
            index=departure_airports.index(st.session_state.route_filters['起飞机场']) if st.session_state.route_filters['起飞机场'] in departure_airports else 0,
            key="filter_dep"
        )
        st.session_state.route_filters['起飞机场'] = selected_dep
    
    with col3:
        selected_arr = st.selectbox(
            "落地机场筛选",
            options=arrival_airports,
            index=arrival_airports.index(st.session_state.route_filters['落地机场']) if st.session_state.route_filters['落地机场'] in arrival_airports else 0,
            key="filter_arr"
        )
        st.session_state.route_filters['落地机场'] = selected_arr
    
    with col4:
        selected_match = st.selectbox(
            "匹配状态筛选",
            options=match_statuses,
            index=match_statuses.index(st.session_state.route_filters['匹配状态']) if st.session_state.route_filters['匹配状态'] in match_statuses else 0,
            key="filter_match"
        )
        st.session_state.route_filters['匹配状态'] = selected_match
    
    with col5:
        selected_achievement = st.selectbox(
            "达成状态筛选",
            options=achievement_statuses,
            index=achievement_statuses.index(st.session_state.route_filters['达成']) if st.session_state.route_filters['达成'] in achievement_statuses else 0,
            key="filter_achievement"
        )
        st.session_state.route_filters['达成'] = selected_achievement
    
    col1, col2, col3, col4, col5, col6 = st.columns(6)
    with col6:
        if st.button("🔄 重置所有筛选", use_container_width=True):
            st.session_state.route_filters = {
                '机型': '',
                '起飞机场': '',
                '落地机场': '',
                '匹配状态': '全部',
                '达成': '全部'
            }
            st.rerun()
    
    filtered_df = df.copy()
    
    if st.session_state.route_filters['机型'] != '全部' and st.session_state.route_filters['机型'] != '':
        filtered_df = filtered_df[filtered_df['机型'] == st.session_state.route_filters['机型']]
    
    if st.session_state.route_filters['起飞机场'] != '全部' and st.session_state.route_filters['起飞机场'] != '':
        filtered_df = filtered_df[filtered_df['起飞机场'] == st.session_state.route_filters['起飞机场']]
    
    if st.session_state.route_filters['落地机场'] != '全部' and st.session_state.route_filters['落地机场'] != '':
        filtered_df = filtered_df[filtered_df['落地机场'] == st.session_state.route_filters['落地机场']]
    
    if st.session_state.route_filters['匹配状态'] != '全部':
        filtered_df = filtered_df[filtered_df['匹配状态'] == st.session_state.route_filters['匹配状态']]
    
    if st.session_state.route_filters['达成'] != '全部':
        filtered_df = filtered_df[filtered_df['达成'] == st.session_state.route_filters['达成']]
    
    st.caption(f"📊 当前显示 {len(filtered_df)} / {len(df)} 条记录")
    
    return filtered_df

def fuel_savings_analysis():
    st.markdown("## ⛽ 签派员节油量分析")
    
    if st.session_state.dispatcher_fuel_stats is None or st.session_state.dispatcher_fuel_stats.empty:
        st.info("请先上传数据并点击「计算节油量」")
        return
    
    df = st.session_state.dispatcher_fuel_stats.copy()
    
    total_fuel_saved = df['总节油量'].sum()
    total_fuel_wasted = df[df['总节油量'] < 0]['总节油量'].sum() if '总节油量' in df.columns else 0
    total_fuel_value = df['总节油价值'].sum()
    total_flights = df['总航班数'].sum()
    total_valid_flights = df['有效航班数'].sum() if '有效航班数' in df.columns else 0
    total_new_routes = df['S26新开航线数'].sum() if 'S26新开航线数' in df.columns else 0
    
    col1, col2, col3, col4, col5, col6 = st.columns(6)
    with col1:
        st.metric("总节油量", f"{total_fuel_saved:,.0f} KG")
    with col2:
        st.metric("总多用油量", f"{abs(total_fuel_wasted):,.0f} KG" if total_fuel_wasted < 0 else "0 KG")
    with col3:
        st.metric(f"节油价值(¥{st.session_state.fuel_price_per_ton:,.0f}/吨)", f"¥{total_fuel_value:,.0f}")
    with col4:
        st.metric("总航班数", f"{total_flights:,.0f}")
    with col5:
        st.metric("有效航班数", f"{total_valid_flights:,.0f}")
    with col6:
        st.metric("S26新开航线", f"{total_new_routes:,.0f}")
    
    st.markdown("---")
    
    col1, col2 = st.columns(2)
    with col1:
        sort_options = ['节油排名', '总节油量', '总节油价值', '节油量占比', '平均落地剩油节约', '达成率', '总航班数', '平均节油百分比', '有效航班数', 'S26新开航线数']
        sort_by = st.selectbox("排序方式", options=sort_options, index=0, key="fuel_sort")
    with col2:
        order = st.selectbox("排序顺序", options=['降序', '升序'], index=0, key="fuel_order")
    
    ascending = (order == '升序')
    if sort_by == '节油排名':
        df_sorted = df.sort_values('节油排名', ascending=True).reset_index(drop=True)
    else:
        df_sorted = df.sort_values(by=sort_by, ascending=ascending).reset_index(drop=True)
        df_sorted.insert(0, '节油排名', range(1, len(df_sorted) + 1))
    
    st.subheader("📊 签派员节油排行榜")
    
    display_df = df_sorted[['节油排名', '签派员', '总航班数', '有效航班数', 'S26新开航线数', '总节油量', '总节油价值', '节油量占比',
                            '平均落地剩油节约', '平均节油百分比', '达成率', '达成率排名']].copy()
    display_df['总节油量'] = display_df['总节油量'].apply(lambda x: f"{x:,.0f}")
    display_df['总节油价值'] = display_df['总节油价值'].apply(lambda x: f"¥{x:,.0f}")
    display_df['节油量占比'] = display_df['节油量占比'].apply(lambda x: f"{x:.2f}%")
    display_df['平均落地剩油节约'] = display_df['平均落地剩油节约'].apply(lambda x: f"{x:.0f} KG")
    display_df['平均节油百分比'] = display_df['平均节油百分比'].apply(lambda x: f"{x:.2f}%")
    display_df['达成率'] = display_df['达成率'].apply(lambda x: f"{x:.2f}%")
    
    st.dataframe(display_df, use_container_width=True, hide_index=True)
    
    st.subheader("🥧 节油量占比分布")
    fig_pie = px.pie(
        df_sorted,
        values='总节油量',
        names='签派员',
        title='各签派员节油量占比',
        hole=0.4,
        color_discrete_sequence=px.colors.qualitative.Set3
    )
    fig_pie.update_traces(textposition='inside', textinfo='percent+label')
    fig_pie.update_layout(height=500)
    st.plotly_chart(fig_pie, use_container_width=True)
    
    fig1 = px.bar(
        df_sorted.head(15), 
        x='签派员', 
        y='总节油量',
        text=df_sorted.head(15)['总节油量'].apply(lambda x: f"{x:,.0f}"),
        title='签派员节油量排名 (前15名)',
        color='总节油量',
        color_continuous_scale='RdYlGn',
        color_continuous_midpoint=0
    )
    fig1.update_traces(textposition='outside')
    fig1.update_layout(height=500)
    st.plotly_chart(fig1, use_container_width=True)
    
    fig2 = px.bar(
        df_sorted.head(15), 
        x='签派员', 
        y='平均节油百分比',
        text=df_sorted.head(15)['平均节油百分比'].apply(lambda x: f"{x:.1f}%"),
        title='签派员平均节油百分比排名 (前15名)',
        color='平均节油百分比',
        color_continuous_scale='RdYlGn',
        color_continuous_midpoint=0
    )
    fig2.update_traces(textposition='outside')
    fig2.update_layout(height=500)
    st.plotly_chart(fig2, use_container_width=True)

def dispatcher_analysis():
    st.markdown("## 👨‍✈️ 签派员达成率分析")
    
    if st.session_state.dispatcher_stats is None or st.session_state.dispatcher_stats.empty:
        st.info("请先上传数据并点击「计算签派员达成率」")
        return
    
    df = st.session_state.dispatcher_stats.copy()
    
    total_imported = df['导入基准值使用数'].sum() if '导入基准值使用数' in df.columns else 0
    total_2025 = df['使用2025数据数'].sum() if '使用2025数据数' in df.columns else 0
    total_new_routes = df['S26新开航线数'].sum() if 'S26新开航线数' in df.columns else 0
    
    st.info(f"📊 签派员统计概况：使用2025年数据 {total_2025} 条航线 | 使用导入基准值 {total_imported} 条航线 | S26新开航线 {total_new_routes} 条")
    st.info(f"📌 当前附加值: {st.session_state.add_value} KG (已加入基准值计算)")
    st.info(f"✅ 达成条件：实际剩油 < (基准值 + 附加值)")
    st.info(f"🆕 S26新开航线：2026年新开航线且未录入基准值，不计入统计，录入基准值后自动转为正常航线")
    
    col1, col2 = st.columns(2)
    with col1:
        sort_options = ['达成率', '总航班数', '达成航班数', '有效航班数', 'S26新开航线数', '平均剩油_2026', '平均原始基准值', '平均基准值', '导入基准值使用数']
        sort_by = st.selectbox("排序方式", options=sort_options, index=0, key="dispatcher_sort")
    with col2:
        order = st.selectbox("排序顺序", options=['降序', '升序'], index=0, key="dispatcher_order")
    
    ascending = (order == '升序')
    df_sorted = df.sort_values(by=sort_by, ascending=ascending).reset_index(drop=True)
    df_sorted.insert(0, '排名', range(1, len(df_sorted) + 1))
    
    st.subheader("📊 签派员达成率排行榜")
    
    display_df = df_sorted[['排名', '签派员', '总航班数', '有效航班数', 'S26新开航线数', '达成航班数', '达成率', 
                            '平均剩油_2026', '平均原始基准值', '平均基准值', '导入基准值使用数', '使用2025数据数']].copy()
    display_df['达成率'] = display_df['达成率'].apply(lambda x: f"{x:.2f}%")
    display_df['平均剩油_2026'] = display_df['平均剩油_2026'].apply(lambda x: f"{x:.0f}")
    display_df['平均原始基准值'] = display_df['平均原始基准值'].apply(lambda x: f"{x:.0f}" if x > 0 else "-")
    display_df['平均基准值'] = display_df['平均基准值'].apply(lambda x: f"{x:.0f}" if x > 0 else "-")
    
    st.dataframe(display_df, use_container_width=True, hide_index=True)
    
    fig = px.bar(
        df_sorted.head(15), 
        x='签派员', 
        y='达成率',
        text=df_sorted.head(15)['达成率'].apply(lambda x: f"{x:.1f}%"),
        title='签派员达成率排名 (前15名)',
        color='达成率',
        color_continuous_scale='RdYlGn',
        range_y=[0, 100]
    )
    fig.update_traces(textposition='outside')
    fig.update_layout(height=500)
    st.plotly_chart(fig, use_container_width=True)

def main():
    # 启动时加载保存的基准值
    if not st.session_state.benchmark_values:
        saved_values = load_benchmark_values()
        if saved_values:
            st.session_state.benchmark_values = saved_values
            # 同步到processed_data
            if st.session_state.processed_data is not None:
                for route_key, value in saved_values.items():
                    mask = st.session_state.processed_data['route_key'] == route_key
                    if mask.any():
                        st.session_state.processed_data.loc[mask, '导入基准值'] = value
    
    st.markdown("""
    <div class="main-header">
        <h1>⛽ 签派员节油统计系统</h1>
        <p>计划落地剩油分析 | 航线对比 | 达成率统计 | 签派员分析 | 节油量计算 | 基准值批量导入</p>
        <p style="font-size: 14px; margin-top: 8px;">
            📐 波音公式：每减少450公斤落地剩油，航线耗油减少0.5%<br>
            基准值来源：2025年匹配数据 或 批量导入<br>
            节油量 = 计划航线耗油 × ((基准值 + 附加值 - 实际剩油) / 450) × 0.5% × 航班次数<br>
            ✅ 达成条件：实际剩油 < 基准值 + 附加值<br>
            🆕 S26新开航线：2026年新开航线且未录入基准值，不计入统计
        </p>
    </div>
    """, unsafe_allow_html=True)
    
    with st.sidebar:
        st.markdown('<div class="sidebar-header">📁 数据加载</div>', unsafe_allow_html=True)
        file_2025 = st.file_uploader("上传2025年数据", type=['xlsx', 'xls'], key="2025")
        file_2026 = st.file_uploader("上传2026年数据", type=['xlsx', 'xls'], key="2026")
        
        if file_2025:
            with st.spinner("加载中..."):
                st.session_state.data_2025 = load_excel(file_2025)
                if st.session_state.data_2025 is not None:
                    st.success(f"✅ 2025年: {len(st.session_state.data_2025)}条")
                    st.session_state.airport_stats = get_airport_stats(st.session_state.data_2025)
        
        if file_2026:
            with st.spinner("加载中..."):
                st.session_state.data_2026 = load_excel(file_2026)
                if st.session_state.data_2026 is not None:
                    st.success(f"✅ 2026年: {len(st.session_state.data_2026)}条")
                    stats2 = get_airport_stats(st.session_state.data_2026)
                    for ap, stat in stats2.items():
                        if ap in st.session_state.airport_stats:
                            st.session_state.airport_stats[ap]['总出现次数'] += stat['总出现次数']
                        else:
                            st.session_state.airport_stats[ap] = stat
        
        st.divider()
        
        if not st.session_state.exclude_airports:
            loaded = load_airport_settings()
            if loaded:
                st.session_state.exclude_airports = loaded
                st.session_state.airport_selection = loaded
        
        airport_manager()
        
        st.divider()
        
        st.markdown('<div class="sidebar-header">⚙️ 参数设置</div>', unsafe_allow_html=True)
        
        st.info("💡 附加值说明：正值放宽标准（更容易达成），负值严格标准")
        new_add_value = st.number_input("附加值(基准值偏移) - KG", value=st.session_state.add_value, step=50.0)
        if new_add_value != st.session_state.add_value:
            st.session_state.add_value = new_add_value
            st.session_state.achievement_calculated = False
            st.rerun()
        
        new_fuel_price_per_ton = st.number_input("油价(元/吨)", value=st.session_state.fuel_price_per_ton, step=100.0, min_value=0.0)
        if new_fuel_price_per_ton != st.session_state.fuel_price_per_ton:
            st.session_state.fuel_price_per_ton = new_fuel_price_per_ton
            st.rerun()
        
        st.divider()
        
        st.markdown('<div class="sidebar-header">🎯 操作</div>', unsafe_allow_html=True)
        
        if st.button("📊 处理航线数据", type="primary", use_container_width=True):
            if st.session_state.data_2025 is not None and st.session_state.data_2026 is not None:
                with st.spinner("处理中..."):
                    df1 = filter_flights(st.session_state.data_2025, st.session_state.exclude_airports)
                    df2 = filter_flights(st.session_state.data_2026, st.session_state.exclude_airports)
                    stats1 = calculate_route_stats(df1, 2025)
                    stats2 = calculate_route_stats(df2, 2026)
                    st.session_state.processed_data = compare_routes(stats1, stats2)
                    # 同步已保存的基准值
                    if st.session_state.benchmark_values:
                        for route_key, value in st.session_state.benchmark_values.items():
                            mask = st.session_state.processed_data['route_key'] == route_key
                            if mask.any():
                                st.session_state.processed_data.loc[mask, '导入基准值'] = value
                    st.session_state.achievement_calculated = False
                    st.session_state.last_import_result = None
                    st.success("航线数据处理完成")
                    st.rerun()
            else:
                st.error("请先上传数据")
        
        if st.button("👨‍✈️ 计算签派员达成率", use_container_width=True):
            if st.session_state.data_2025 is not None and st.session_state.data_2026 is not None:
                with st.spinner("计算中..."):
                    stats, detail = calculate_dispatcher_stats_from_original(
                        st.session_state.data_2025,
                        st.session_state.data_2026,
                        st.session_state.add_value,
                        st.session_state.exclude_airports
                    )
                    st.session_state.dispatcher_stats = stats
                    st.session_state.dispatcher_detail = detail
                    st.success("签派员达成率计算完成")
                    st.rerun()
            else:
                st.error("请先上传数据")
        
        if st.button("⛽ 计算节油量", use_container_width=True):
            if st.session_state.data_2025 is not None and st.session_state.data_2026 is not None:
                with st.spinner("计算中..."):
                    fuel_stats, fuel_detail = calculate_dispatcher_fuel_savings(
                        st.session_state.data_2025,
                        st.session_state.data_2026,
                        st.session_state.add_value,
                        st.session_state.exclude_airports,
                        st.session_state.fuel_price_per_ton
                    )
                    st.session_state.dispatcher_fuel_stats = fuel_stats
                    st.session_state.dispatcher_fuel_detail = fuel_detail
                    st.success("节油量计算完成")
                    st.rerun()
            else:
                st.error("请先上传数据")
        
        if st.button("📈 计算航线达成率", use_container_width=True):
            if st.session_state.processed_data is not None:
                st.session_state.processed_data = calculate_achievement(st.session_state.processed_data, st.session_state.add_value)
                save_benchmark_values()
                st.success("航线达成率计算完成，基准值已保存")
                st.rerun()
            else:
                st.error("请先处理航线数据")
        
        if st.button("🗑️ 清除结果", use_container_width=True):
            st.session_state.processed_data = None
            st.session_state.dispatcher_stats = None
            st.session_state.dispatcher_detail = None
            st.session_state.dispatcher_fuel_stats = None
            st.session_state.dispatcher_fuel_detail = None
            st.session_state.achievement_calculated = False
            st.session_state.last_import_result = None
            st.rerun()
    
    tab1, tab2, tab3, tab4, tab5, tab6 = st.tabs(["📋 航线对比结果", "👨‍✈️ 签派员分析", "⛽ 节油量分析", "📊 达成率统计", "🆕 S26新开航线管理", "💾 基准值管理"])
    
    with tab1:
        if st.session_state.processed_data is not None:
            df = st.session_state.processed_data
            
            total_routes = len(df)
            matched = len(df[df['匹配状态'] == '已匹配'])
            unmatched = len(df[df['匹配状态'] == '未匹配'])
            unmatched_with_benchmark = len(df[(df['匹配状态'] == '未匹配') & (df['导入基准值'] > 0)])
            s26_new_routes = len(df[(df['匹配状态'] == '未匹配') & (df['导入基准值'] <= 0)])
            
            if st.session_state.achievement_calculated:
                valid = df[df['达成'] != 'S26新开航线']
                total_valid = len(valid)
                achieved = len(valid[valid['达成'] == '是'])
            else:
                total_valid = 0
                achieved = 0
            
            c1, c2, c3, c4, c5, c6, c7 = st.columns(7)
            with c1:
                st.metric("总航线数", total_routes)
            with c2:
                st.metric("已匹配航线", matched, delta=f"{matched/total_routes*100:.0f}%" if total_routes>0 else None)
            with c3:
                st.metric("未匹配(已设基准值)", unmatched_with_benchmark)
            with c4:
                st.metric("S26新开航线", s26_new_routes)
            with c5:
                st.metric("达成航班数", achieved, delta=f"{achieved}/{total_valid}" if total_valid>0 else "未计算")
            with c6:
                rate = achieved/total_valid*100 if total_valid>0 else 0
                st.metric("总体达成率", f"{rate:.1f}%" if total_valid>0 else "未计算")
            with c7:
                st.metric("有效航线数", total_valid)
            
            if st.session_state.exclude_airports:
                with st.expander(f"🚫 已排除机场 ({len(st.session_state.exclude_airports)}个)", expanded=False):
                    cols = st.columns(8)
                    for i, ap in enumerate(st.session_state.exclude_airports[:40]):
                        cols[i % 8].code(ap)
            
            filtered_df = route_filter_interface(df)
            
            # 只显示可读列，不显示可编辑的手动基准值
            display_cols = ['序号', '机型', '起飞机场', '落地机场', '平均剩油_2026', '航班次数_2026', 
                            '平均剩油_2025', '航班次数_2025', '匹配状态', '导入基准值', '达成']
            
            if '序号' not in filtered_df.columns:
                filtered_df.insert(0, '序号', range(1, len(filtered_df) + 1))
            
            st.dataframe(filtered_df[display_cols], hide_index=True, use_container_width=True, height=400)
            
            if s26_new_routes > 0:
                st.warning(f"⚠️ 还有 {s26_new_routes} 条S26新开航线未设置基准值，请使用「S26新开航线管理」标签页批量设置")
            elif not st.session_state.achievement_calculated:
                st.info("💡 提示：基准值设置完成后，请点击「计算航线达成率」更新结果")
        else:
            st.info("请先在侧边栏上传数据并点击「处理航线数据」")
    
    with tab2:
        dispatcher_analysis()
    
    with tab3:
        fuel_savings_analysis()
    
    with tab4:
        if st.session_state.processed_data is not None:
            df = st.session_state.processed_data
            
            st.markdown("### 📊 航线达成率统计")
            if st.session_state.achievement_calculated:
                valid_df = df[df['达成'] != 'S26新开航线']
                type_stats = valid_df.groupby('机型').agg(
                    总航班=('达成', 'count'),
                    达成航班=('达成', lambda x: (x == '是').sum())
                ).reset_index()
                type_stats['达成率'] = type_stats['达成航班'] / type_stats['总航班'] * 100
                type_stats = type_stats.sort_values('达成率', ascending=False)
                type_stats.insert(0, '排名', range(1, len(type_stats) + 1))
                st.dataframe(type_stats, use_container_width=True)
                
                st.markdown("### ⚠️ 未达成航班列表")
                failed = df[df['达成'] == '否']
                if len(failed) > 0:
                    failed_display = failed[['序号', '机型', '起飞机场', '落地机场', '平均剩油_2026', '平均剩油_2025', '最终基准值']].copy()
                    failed_display.columns = ['序号', '机型', '起飞机场', '落地机场', '2026平均剩油', '2025平均剩油', '最终基准值']
                    st.dataframe(failed_display, use_container_width=True)
                    st.caption(f"共 {len(failed)} 个未达成航班")
                else:
                    st.success("🎉 所有有效航班均已达成")
                
                st.markdown("### 🆕 S26新开航线列表")
                new_routes = df[df['达成'] == 'S26新开航线']
                if len(new_routes) > 0:
                    new_display = new_routes[['序号', '机型', '起飞机场', '落地机场', '平均剩油_2026', '航班次数_2026']].copy()
                    new_display.columns = ['序号', '机型', '起飞机场', '落地机场', '2026平均剩油', '航班次数']
                    st.dataframe(new_display, use_container_width=True)
                    st.caption(f"共 {len(new_routes)} 条S26新开航线（未录入基准值，不计入达成率统计）")
                    st.info("💡 提示：请前往「S26新开航线管理」标签页设置基准值，设置后将自动转为正常航线并纳入统计")
                else:
                    st.success("🎉 无S26新开航线")
            else:
                st.info("请先点击「计算航线达成率」")
            
            st.markdown("### 📥 导出结果")
            output = BytesIO()
            with pd.ExcelWriter(output, engine='openpyxl') as writer:
                df.to_excel(writer, sheet_name='航线对比结果', index=False)
                if st.session_state.achievement_calculated:
                    type_stats = df[df['达成'] != 'S26新开航线'].groupby('机型').agg(
                        总航班=('达成', 'count'),
                        达成航班=('达成', lambda x: (x == '是').sum())
                    ).reset_index()
                    type_stats['达成率'] = type_stats['达成航班'] / type_stats['总航班'] * 100
                    if not type_stats.empty:
                        type_stats.to_excel(writer, sheet_name='达成率统计', index=False)
                if st.session_state.dispatcher_stats is not None and not st.session_state.dispatcher_stats.empty:
                    st.session_state.dispatcher_stats.to_excel(writer, sheet_name='签派员统计', index=False)
                if st.session_state.dispatcher_fuel_stats is not None and not st.session_state.dispatcher_fuel_stats.empty:
                    st.session_state.dispatcher_fuel_stats.to_excel(writer, sheet_name='节油量统计', index=False)
            st.download_button("下载Excel报表", data=output.getvalue(), file_name="签派员节油统计结果.xlsx", use_container_width=True)
        else:
            st.info("请先在侧边栏处理数据")
    
    with tab5:
        s26_management_interface()
    
    with tab6:
        benchmark_persistence_interface()

if __name__ == "__main__":
    main()