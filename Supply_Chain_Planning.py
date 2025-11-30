import streamlit as st
import pandas as pd
import numpy as np
from sklearn.cluster import KMeans
import plotly.express as px
import plotly.graph_objects as go
from plotly.subplots import make_subplots
import io
import os
import requests
import time

class ExcelVisualizer:
    """
    用于增强Excel报告的可视化工具类，添加仪表板和样式
    """
    
    @staticmethod
    def add_dashboard_and_styles(writer, analyzer, df_rec, df_logs):
        """
        为Excel报告添加仪表板和样式
        
        参数:
        writer: pandas ExcelWriter对象
        analyzer: SupplyChainAnalyzer对象，包含分析结果
        df_rec: 推荐地点的DataFrame
        df_logs: 日志DataFrame
        """
        # 获取workbook和xlsxwriter对象
        workbook = writer.book
        
        # 创建一个新的仪表板工作表
        dashboard_sheet = workbook.add_worksheet('00_管理驾驶舱')
        
        # 设置标题和基本信息
        dashboard_sheet.write('A1', '风电塔筒供应链智能决策报告')
        dashboard_sheet.write('A2', '分析时间: ' + time.strftime('%Y-%m-%d %H:%M:%S'))
        
        # 添加总体指标
        dashboard_sheet.write('A4', '关键指标概览')
        
        # 计算关键指标
        total_demand = analyzer.projects['需求_吨'].sum()
        total_capacity = analyzer.factories[analyzer.factories['是否合供'] == '是']['初始产能_吨'].sum()
        global_saturation = analyzer.factories[analyzer.factories['是否合供'] == '是']['已分配_吨'].sum() / total_capacity if total_capacity else 0
        
        # 写入指标数据
        dashboard_sheet.write('A5', '总需求量(万吨):')
        dashboard_sheet.write('B5', f"{total_demand/10000:.1f}")
        
        dashboard_sheet.write('A6', '有效产能(万吨):')
        dashboard_sheet.write('B6', f"{total_capacity/10000:.1f}")
        
        dashboard_sheet.write('A7', '整体供应链饱和度:')
        dashboard_sheet.write('B7', f"{global_saturation:.1%}")
        
        # 添加决策建议
        dashboard_sheet.write('A9', '决策建议:')
        if global_saturation > 0.8:
            dashboard_sheet.write('B9', '立即框采锁定 (饱和度>80%)')
        elif global_saturation > 0.5:
            dashboard_sheet.write('B9', '关注市场动态 (饱和度50-80%)')
        else:
            dashboard_sheet.write('B9', '市场竞价策略 (饱和度<50%)')
        
        # 设置样式
        header_format = workbook.add_format({
            'bold': True,
            'text_wrap': True,
            'valign': 'top',
            'fg_color': '#D7E4BC',
            'border': 1})
        
        metric_format = workbook.add_format({
            'num_format': '#,##0.0',
            'bold': True,
            'border': 1})
        
        percent_format = workbook.add_format({
            'num_format': '0.0%',
            'bold': True,
            'border': 1})
        
        # 应用样式到关键区域
        
        # 为标题应用粗体
        title_format = workbook.add_format({'bold': True, 'font_size': 16})
        dashboard_sheet.write('A1', '风电塔筒供应链智能决策报告', title_format)
        
        # 为各工作表添加基本样式
        for sheet_name in writer.sheets:
            worksheet = writer.sheets[sheet_name]
            # 设置列宽
            worksheet.set_column('A:A', 15)
        
        # 为01_供需深度分析工作表添加条件格式
        if '01_供需深度分析' in writer.sheets:
            worksheet = writer.sheets['01_供需深度分析']
            
            # 直接使用DataFrame信息来添加条件格式
            if '供应链饱和度' in analyzer.analysis_reports['供需深度分析'].columns:
                # 获取数据行数
                row_count = len(analyzer.analysis_reports['供需深度分析']) + 1
                # 找到供应链饱和度列的索引（假设列名在第0行）
                sat_col = list(analyzer.analysis_reports['供需深度分析'].columns).index('供应链饱和度')
                
                # 添加条件格式 - 高饱和度红色
                worksheet.conditional_format(1, sat_col, row_count, sat_col, {
                    'type': 'cell',
                    'criteria': '>=',
                    'value': 0.8,
                    'format': workbook.add_format({'bg_color': '#FFC7CE', 'font_color': '#9C0006'})
                })
                
                # 添加条件格式 - 中等饱和度黄色
                worksheet.conditional_format(1, sat_col, row_count, sat_col, {
                    'type': 'cell',
                    'criteria': 'between',
                    'minimum': 0.5,
                    'maximum': 0.8,
                    'format': workbook.add_format({'bg_color': '#FFEB9C', 'font_color': '#9C6500'})
                })
                
                # 添加条件格式 - 低饱和度绿色
                worksheet.conditional_format(1, sat_col, row_count, sat_col, {
                    'type': 'cell',
                    'criteria': '<',
                    'value': 0.5,
                    'format': workbook.add_format({'bg_color': '#C6EFCE', 'font_color': '#006100'})
                })
        
        # 为00_管理驾驶舱添加样式
        dashboard_sheet.set_column('A:A', 25)
        dashboard_sheet.set_column('B:B', 20)
        dashboard_sheet.set_row(0, 30)
        
        # 设置活动工作表为仪表板
        dashboard_sheet.activate()

# ==========================================
#  配置与常量
# ==========================================
st.set_page_config(page_title="ENV-风电塔筒供应链规划系统 V1.0", layout="wide", page_icon="🌍")

class Config:
    # --- 视觉样式配置 ---
    COLOR_ECO_LINE = 'rgba(46, 204, 113, 0.6)'   # 翡翠绿，经济运距
    COLOR_LONG_LINE = 'rgba(231, 76, 60, 0.6)'   # 红色，长距离
    COLOR_PROJ_MET = '#95A5A6'                   # 灰色，已满足项目
    COLOR_PROJ_UNMET = '#E67E22'                 # 橙色，缺口项目
    COLOR_PROJ_IMPORTANT = '#FF0066'             # 亮粉色，重点项目 (高亮)
    COLOR_REC_SITE = '#F1C40F'                   # 金色，推荐选址（带数字优先级）
    COLOR_FACTORY_VALID = '#3498DB'              # 蓝色，合供工厂
    COLOR_FACTORY_INVALID = '#E74C3C'            # 红色，非合供工厂（斜纹）
    
    # 地图相关
    TORTUOSITY_FACTOR = 1.35 
    GAODE_TILE_URL = "http://wprd01.is.autonavi.com/appmaptile?x={x}&y={y}&z={z}&lang=zh_cn&size=1&scl=1&style=7"
    CACHE_FILE = "location_cache.csv"            # 地理位置缓存文件

    # 行政区域映射字典
    REGION_MAP = {
        '华北': ['北京市', '天津市', '河北省', '山西省', '内蒙古自治区'],
        '东北': ['辽宁省', '吉林省', '黑龙江省'],
        '华东': ['上海市', '江苏省', '浙江省', '安徽省', '福建省', '江西省', '山东省', '台湾省'],
        '中南': ['河南省', '湖北省', '湖南省', '广东省', '广西壮族自治区', '海南省', '香港特别行政区', '澳门特别行政区'],
        '西南': ['重庆市', '四川省', '贵州省', '云南省', '西藏自治区'],
        '西北': ['陕西省', '甘肃省', '青海省', '宁夏回族自治区', '新疆维吾尔自治区']
    }

# ==========================================
#  工具类：地理位置缓存与API管理
# ==========================================
class GeoCacheManager:
    def __init__(self, api_key):
        self.api_key = api_key
        self.cache_df = pd.DataFrame()
        self._load_cache()

    def _load_cache(self):
        if os.path.exists(Config.CACHE_FILE):
            try:
                self.cache_df = pd.read_csv(Config.CACHE_FILE)
                # 确保经纬度是浮点数，用于匹配
                self.cache_df['key'] = self.cache_df.apply(lambda x: f"{float(x['经度']):.6f}_{float(x['纬度']):.6f}", axis=1)
            except:
                self.cache_df = pd.DataFrame(columns=['经度', '纬度', '省份', '城市', 'key'])
        else:
            self.cache_df = pd.DataFrame(columns=['经度', '纬度', '省份', '城市', 'key'])

    def _fetch_regeo(self, lon, lat):
        """调用高德API进行逆地理编码"""
        if not self.api_key:
            return "未知", "未知"
        
        url = "https://restapi.amap.com/v3/geocode/regeo"
        params = {
            'key': self.api_key,
            'location': f"{lon},{lat}",
            'extensions': 'base',
            'radius': 1000
        }
        try:
            res = requests.get(url, params=params, timeout=2)
            data = res.json()
            if data['status'] == '1':
                comp = data['regeocode']['addressComponent']
                prov = comp['province'] if comp['province'] else "未知"
                city = comp['city'] if comp['city'] else (prov if prov.endswith('市') else "未知") # 直辖市处理
                return prov, city
        except:
            pass
        return "未知", "未知"

    def process_locations(self, df_list):
        """
        处理传入的DataFrame列表。
        逻辑：
        1. 识别所有经纬度。
        2. 调用API或缓存获取地理信息。
        3. 将获取到的地理信息仅填入DataFrame中【省份/城市】为空的单元格，绝不覆盖已有数据。
        """
        # 1. 提取当前所有唯一坐标
        all_coords = []
        for df in df_list:
            if '经度' in df.columns and '纬度' in df.columns:
                temp = df[['经度', '纬度']].drop_duplicates()
                all_coords.append(temp)
        
        if not all_coords:
            return df_list

        current_coords = pd.concat(all_coords).drop_duplicates()
        current_coords['key'] = current_coords.apply(lambda x: f"{float(x['经度']):.6f}_{float(x['纬度']):.6f}", axis=1)
        
        # 2. 缓存管理与API调用 (保持原有逻辑，建立坐标->地址的映射库)
        if not self.cache_df.empty:
            merged = pd.merge(current_coords, self.cache_df[['key', '省份', '城市']], on='key', how='left')
        else:
            merged = current_coords.copy()
            merged['省份'] = np.nan
            merged['城市'] = np.nan

        to_fetch_mask = merged['省份'].isna() | (merged['省份'] == '未知')
        to_fetch_df = merged[to_fetch_mask]
        
        if self.api_key and not to_fetch_df.empty:
            total = len(to_fetch_df)
            prog_bar = st.progress(0, text=f"正在通过高德API解析 {total} 个新坐标地址...")
            
            for idx, (i, row) in enumerate(to_fetch_df.iterrows()):
                p, c = self._fetch_regeo(row['经度'], row['纬度'])
                merged.at[i, '省份'] = p
                merged.at[i, '城市'] = c
                time.sleep(0.05) 
                prog_bar.progress((idx + 1) / total)
            prog_bar.empty()
        elif not self.api_key and not to_fetch_df.empty:
            merged.loc[to_fetch_mask, '省份'] = '未知'
            merged.loc[to_fetch_mask, '城市'] = '未知'

        # 保存缓存
        save_cols = ['经度', '纬度', '省份', '城市']
        merged[save_cols].to_csv(Config.CACHE_FILE, index=False)
        self.cache_df = merged[['经度', '纬度', '省份', '城市', 'key']]

        # 3. 将地理信息【回填】到原始DataFrame
        # 核心逻辑：优先保留Excel原有数据
        lookup_dict = merged.set_index('key')[['省份', '城市']].to_dict('index')
        
        result_dfs = []
        for df in df_list:
            if '经度' in df.columns and '纬度' in df.columns:
                # 生成key用于查找
                keys = df.apply(lambda x: f"{float(x['经度']):.6f}_{float(x['纬度']):.6f}", axis=1)
                
                # --- 核心修改开始 ---
                
                # 1. 确保列存在
                if '省份' not in df.columns: df['省份'] = np.nan
                if '城市' not in df.columns: df['城市'] = np.nan

                # 2. 将空字符串、全空格字符串清洗为NaN，以便fillna工作
                df['省份'] = df['省份'].replace(r'^\s*$', np.nan, regex=True)
                df['城市'] = df['城市'].replace(r'^\s*$', np.nan, regex=True)
                
                # 3. 从 lookup_dict 准备推导数据
                derived_prov = keys.map(lambda k: lookup_dict.get(k, {}).get('省份', np.nan))
                derived_city = keys.map(lambda k: lookup_dict.get(k, {}).get('城市', np.nan))
                
                # 4. 仅在NaN处填充，保留原有数据
                df['省份'] = df['省份'].fillna(derived_prov).fillna('未知')
                df['城市'] = df['城市'].fillna(derived_city).fillna('未知')
                
                # --- 核心修改结束 ---
                
            result_dfs.append(df)
            
        return result_dfs

# ==========================================
#  核心逻辑层
# ==========================================

class DistanceCalculator:
    def __init__(self, api_key=None, use_api=False):
        self.api_key = api_key
        self.use_api = use_api

    @staticmethod
    def haversine_vectorized(lon1, lat1, lon2, lat2):
        """向量化大圆距离计算"""
        lon1, lat1, lon2, lat2 = map(np.radians, [lon1, lat1, lon2, lat2])
        dlon = lon2 - lon1
        dlat = lat2 - lat1
        a = np.sin(dlat/2.0)**2 + np.cos(lat1) * np.cos(lat2) * np.sin(dlon/2.0)**2
        c = 2 * np.arcsin(np.sqrt(a))
        return c * 6371 

    def get_distance_matrix(self, lons1, lats1, lons2, lats2):
        """计算距离矩阵"""
        raw_dist = self.haversine_vectorized(lons1, lats1, lons2, lats2)
        return raw_dist * Config.TORTUOSITY_FACTOR

class SupplyChainAnalyzer:
    def __init__(self, mw_to_tons, eco_dist, max_dist, new_site_count, calc_engine, geo_manager):
        self.mw_to_tons = mw_to_tons
        self.eco_dist = eco_dist
        self.max_dist = max_dist
        self.new_site_count = new_site_count
        self.calc = calc_engine
        self.geo_manager = geo_manager
        self.projects = None
        self.factories = None
        self.logs = []

    def load_data(self, df_proj, df_fact):
        # 验证必需列
        proj_cols = ['项目ID', '经度', '纬度']
        fact_cols = ['工厂ID', '工厂名称', '年产能_吨', '经度', '纬度']
        
        for col in proj_cols:
            if col not in df_proj.columns:
                raise ValueError(f"项目数据缺少必需列: {col}")
        for col in fact_cols:
            if col not in df_fact.columns:
                raise ValueError(f"工厂数据缺少必需列: {col}")
        
        self.projects = df_proj.copy()
        # 转换容量到吨
        if '项目容量_MW' in self.projects.columns:
            self.projects['需求_吨'] = self.projects['项目容量_MW'] * self.mw_to_tons
        else:
            self.projects['需求_吨'] = 0
        
        self.projects['已满足_吨'] = 0
        self.projects['缺口_吨'] = self.projects['需求_吨']
        
        self.factories = df_fact.copy()
        self.factories['初始产能_吨'] = self.factories['年产能_吨']
        self.factories['已分配_吨'] = 0
        self.factories['剩余产能_吨'] = self.factories['年产能_吨']
        
        if '是否合供' not in self.factories.columns:
            self.factories['是否合供'] = '是'
        
        # === 调用地理位置处理逻辑 (API/缓存) ===
        # 此时方法内部会处理“优先保留Excel数据”的逻辑
        self.projects, self.factories = self.geo_manager.process_locations([self.projects, self.factories])
        
        # 补充行政大区信息
        self.projects = self._augment_regions(self.projects)
        self.factories = self._augment_regions(self.factories)
        
        self.logs = []

    def _augment_regions(self, df):
        """
        处理行政大区列。
        逻辑：如果Excel已有【行政大区】，保留；如果没有，则根据【省份】推导。
        """
        prov_to_reg = {p: r for r, provs in Config.REGION_MAP.items() for p in provs}
        
        # 1. 确保省份列存在且干净
        if '省份' not in df.columns:
            df['省份'] = '未知'
        
        # 2. 准备行政大区列
        if '行政大区' not in df.columns:
            df['行政大区'] = np.nan
        else:
            # 清洗已有的行政大区，空字符转NaN
            df['行政大区'] = df['行政大区'].replace(r'^\s*$', np.nan, regex=True)
        
        # 3. 定义推导逻辑
        def get_reg(prov):
            if not isinstance(prov, str) or prov.strip() == '' or prov == '未知':
                return "未知"
            if prov in prov_to_reg:
                return prov_to_reg[prov]
            for p_full, r_val in prov_to_reg.items():
                if prov in p_full:
                    return r_val
            return "其他"

        # 4. 计算推导值（基于省份）
        derived_regions = df['省份'].apply(get_reg)
        
        # 5. 仅填充缺失的行政大区
        df['行政大区'] = df['行政大区'].fillna(derived_regions).fillna('未知')
        
        return df

    def run_optimization(self):
        qualified_mask = self.factories['是否合供'] == '是'
        active_factories = self.factories[qualified_mask]
        
        if active_factories.empty:
            st.warning("没有找到合供的供应商，无法进行分配。")
            return

        p_lats = self.projects['纬度'].values[:, np.newaxis]
        p_lons = self.projects['经度'].values[:, np.newaxis]
        f_lats = active_factories['纬度'].values[np.newaxis, :]
        f_lons = active_factories['经度'].values[np.newaxis, :]
        
        dist_matrix = self.calc.get_distance_matrix(p_lons, p_lats, f_lons, f_lats)
        p_indices, f_temp_indices = np.indices(dist_matrix.shape)
        
        edges = pd.DataFrame({
            'p_idx': p_indices.flatten(),
            'f_idx': active_factories.index[f_temp_indices.flatten()],
            'dist': dist_matrix.flatten()
        })
        
        edges.sort_values('dist', inplace=True)
        
        # 分配
        self._allocate(edges, max_dist=self.eco_dist, phase="R1_经济运距(优)")
        self._allocate(edges, min_dist=self.eco_dist, max_dist=self.max_dist, phase="R2_长距调货(差)")

    def _allocate(self, edges, max_dist=None, min_dist=None, phase=""):
        mask = pd.Series(True, index=edges.index)
        if max_dist: mask &= (edges['dist'] <= max_dist)
        if min_dist: mask &= (edges['dist'] > min_dist)
        
        valid_edges = edges[mask]
        
        for _, row in valid_edges.iterrows():
            p_idx, f_idx, dist = int(row['p_idx']), int(row['f_idx']), row['dist']
            rem_demand = self.projects.at[p_idx, '缺口_吨']
            rem_supply = self.factories.at[f_idx, '剩余产能_吨']
            
            if rem_demand > 0.1 and rem_supply > 0.1:
                deal = min(rem_demand, rem_supply)
                self.projects.at[p_idx, '缺口_吨'] -= deal
                self.projects.at[p_idx, '已满足_吨'] += deal
                self.factories.at[f_idx, '剩余产能_吨'] -= deal
                self.factories.at[f_idx, '已分配_吨'] += deal
                
                self.logs.append({
                    '项目ID': self.projects.at[p_idx, '项目ID'],
                    '项目经度': self.projects.at[p_idx, '经度'],
                    '项目纬度': self.projects.at[p_idx, '纬度'],
                    '工厂ID': self.factories.at[f_idx, '工厂ID'],
                    '工厂名称': self.factories.at[f_idx, '工厂名称'],
                    '工厂经度': self.factories.at[f_idx, '经度'],
                    '工厂纬度': self.factories.at[f_idx, '纬度'],
                    '运输距离_km': round(dist, 1),
                    '成交量_吨': deal,
                    '分配阶段': phase
                })

    def recommend_sites(self):
        points = []
        unmet = self.projects[self.projects['缺口_吨'] > 10]
        for _, row in unmet.iterrows():
            points.append([row['纬度'], row['经度'], float(row['缺口_吨'])])
        
        df_logs = pd.DataFrame(self.logs)
        if not df_logs.empty:
            long_dist = df_logs[df_logs['分配阶段'].str.contains("R2")]
            for _, row in long_dist.iterrows():
                points.append([row['项目纬度'], row['项目经度'], float(row['成交量_吨']) * 0.8])
        
        if not points: return pd.DataFrame()
            
        points_arr = np.array(points)
        n_clusters = min(self.new_site_count, len(points))
        if n_clusters < 1: return pd.DataFrame()

        kmeans = KMeans(n_clusters=n_clusters, random_state=42, n_init=20)
        kmeans.fit(points_arr[:, :2], sample_weight=points_arr[:, 2])
        
        recs = []
        for i in range(len(kmeans.cluster_centers_)):
            cluster_weight = points_arr[kmeans.labels_ == i, 2].sum()
            recs.append({
                '推荐优先级': i + 1,
                '纬度': kmeans.cluster_centers_[i][0],
                '经度': kmeans.cluster_centers_[i][1],
                '覆盖潜在缺口_吨': int(cluster_weight),
            })
        return pd.DataFrame(recs).sort_values('覆盖潜在缺口_吨', ascending=False)
        
    def analyze_saturation(self):
        """生成区域、省级、市级的饱和度与决策建议分析"""
        
        # 初始化报告字典
        self.analysis_reports = {}
        
        # 获取有效工厂（合供）
        valid_facts = self.factories[self.factories['是否合供'] == '是']
        
        levels = [
            ('区域级', '行政大区'), 
            ('省级', '省份'), 
            # ('市级', '城市') # 市级数据可能过于稀疏，视情况而在下面的逻辑处理
        ]
        
        reports = []
        
        for level_name, col_name in levels:
            # 1. 聚合需求端
            demand_agg = self.projects.groupby(col_name)[['需求_吨', '已满足_吨', '缺口_吨']].sum().reset_index()
            
            # 2. 聚合供应端
            supply_agg = valid_facts.groupby(col_name)[['初始产能_吨', '已分配_吨', '剩余产能_吨']].sum().reset_index()
            
            # 3. 合并
            merged = pd.merge(demand_agg, supply_agg, on=col_name, how='outer').fillna(0)
            
            # 4. 计算关键指标
            merged['供应链饱和度'] = np.where(
                merged['初始产能_吨'] > 0, 
                merged['已分配_吨'] / merged['初始产能_吨'], 
                0
            )
            
            merged['区域供需比'] = np.where(
                merged['初始产能_吨'] > 0,
                merged['需求_吨'] / merged['初始产能_吨'],
                np.inf
            )
            
            # 5. 生成专业建议 (核心逻辑)
            def generate_advice(row):
                advices = []
                # 饱和度建议
                if row['供应链饱和度'] >= 0.85:
                    advices.append("🛑【严重饱和】产能极度紧张，建议立即启动锁价/框采，签署长协保供。")
                elif row['供应链饱和度'] >= 0.6:
                    advices.append("⚠️【紧平衡】供需较为平衡，建议正常招标，关注排产进度。")
                elif row['初始产能_吨'] > 0:
                    advices.append("🟢【宽松】产能过剩，建议利用买方优势压价，可采用现货或短期合同。")
                else:
                    advices.append("⚪【无合供产能】区域内无有效供应商。")
                    
                # 缺口建议
                if row['缺口_吨'] > 50000:
                    advices.append(f"🚩【重大缺口】存在{int(row['缺口_吨']/10000)}万吨缺口，必须引入跨区域调货或开发新供应商。")
                
                return " ".join(advices)

            merged['决策建议'] = merged.apply(generate_advice, axis=1)
            merged['层级'] = level_name
            merged.rename(columns={col_name: '区域名称'}, inplace=True)
            
            # 排序
            merged = merged.sort_values('缺口_吨', ascending=False)
            reports.append(merged)
            
        # 合并所有层级报表
        combined_df = pd.concat(reports, ignore_index=True)
        self.analysis_reports['供需深度分析'] = combined_df
        
        # 生成决策驾驶舱摘要
        total_demand = self.projects['需求_吨'].sum()
        total_gap = self.projects['缺口_吨'].sum()
        avg_sat = valid_facts['已分配_吨'].sum() / valid_facts['初始产能_吨'].sum() if not valid_facts.empty else 0
        
        summary_data = {
            '指标': ['全网总需求', '全网总缺口', '全网缺口率', '合供工厂平均饱和度', '建议行动方案'],
            '数值': [
                f"{total_demand/10000:.2f} 万吨",
                f"{total_gap/10000:.2f} 万吨",
                f"{total_gap/total_demand:.1%}" if total_demand>0 else "0%",
                f"{avg_sat:.1%}",
                "启动框采" if avg_sat > 0.7 or (total_gap/total_demand > 0.3) else "按需采购"
            ],
            '说明': [
                '所有项目需求汇总',
                '未被满足的需求总量',
                '缺口占比',
                '已分配量 / 总有效产能',
                '基于全局饱和度和缺口率的宏观建议'
            ]
        }
        
        self.analysis_reports['决策驾驶舱'] = pd.DataFrame(summary_data)
        
        # 返回合并后的数据，供UI使用
        return combined_df
    
    def generate_report(self, df_rec=None):
        """生成企业级分析报告，包含供需深度分析、决策驾驶舱等"""
        output = io.BytesIO()
        
        # 创建ExcelWriter对象，使用xlsxwriter引擎以支持更多格式
        with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
            # 1. 创建供需深度分析工作表
            df_saturation = self.analyze_saturation()
            df_saturation.to_excel(writer, sheet_name='供需深度分析', index=False)
            
            # 2. 创建决策驾驶舱工作表
            dashboard_data = []
            
            # 计算整体供应链指标
            total_demand = self.projects['需求_吨'].sum()
            total_capacity = self.factories[self.factories['是否合供'] == '是']['初始产能_吨'].sum()
            total_allocated = self.factories[self.factories['是否合供'] == '是']['已分配_吨'].sum()
            total_saturation = total_allocated / total_capacity if total_capacity > 0 else 0
            
            # 添加整体指标
            dashboard_data.append({
                '指标类型': '整体',
                '指标名称': '总需求量',
                '指标值': total_demand,
                '单位': '吨'
            })
            dashboard_data.append({
                '指标类型': '整体',
                '指标名称': '有效产能',
                '指标值': total_capacity,
                '单位': '吨'
            })
            dashboard_data.append({
                '指标类型': '整体',
                '指标名称': '整体供应链饱和度',
                '指标值': total_saturation,
                '单位': '%'
            })
            
            # 添加区域级关键指标
            if hasattr(Config, 'REGION_MAP'):
                for region in Config.REGION_MAP.keys():
                    region_projects = self.projects[self.projects['省份'].isin(Config.REGION_MAP[region])]
                    region_factories = self.factories[
                        (self.factories['省份'].isin(Config.REGION_MAP[region])) & 
                        (self.factories['是否合供'] == '是')
                    ]
                    
                    region_demand = region_projects['需求_吨'].sum()
                    region_capacity = region_factories['初始产能_吨'].sum()
                    region_allocated = region_factories['已分配_吨'].sum()
                    region_saturation = region_allocated / region_capacity if region_capacity > 0 else 0
                    
                    if region_demand > 0 or region_capacity > 0:
                        dashboard_data.append({
                            '指标类型': f'区域-{region}',
                            '指标名称': '供应链饱和度',
                            '指标值': region_saturation,
                            '单位': '%'
                        })
            
            # 创建决策驾驶舱DataFrame
            df_dashboard = pd.DataFrame(dashboard_data)
            df_dashboard.to_excel(writer, sheet_name='决策驾驶舱', index=False)
            
            # 3. 添加推荐选址工作表
            if df_rec is not None and not df_rec.empty:
                df_rec.to_excel(writer, sheet_name='推荐选址', index=False)
            
            # 4. 添加工厂状态工作表
            self.factories.to_excel(writer, sheet_name='工厂状态', index=False)
            
            # 5. 添加项目状态工作表
            self.projects.to_excel(writer, sheet_name='项目状态', index=False)
            
            # 6. 添加物流明细工作表
            if hasattr(self, 'logs') and self.logs:
                pd.DataFrame(self.logs).to_excel(writer, sheet_name='物流明细', index=False)
            
            # 使用ExcelVisualizer添加样式和仪表板
            ExcelVisualizer.add_dashboard_and_styles(writer, self, df_rec, pd.DataFrame(self.logs) if hasattr(self, 'logs') and self.logs else None)
        
        return output.getvalue()

# ==========================================\n#  UI 表现层 (Streamlit)\n# ==========================================

st.sidebar.header("📶 参数与控制台")

st.sidebar.subheader("1. 基础参数")
mw_to_tons = st.sidebar.number_input("转换系数 (吨/MW)", value=56)
eco_dist = st.sidebar.slider("经济运距阈值 (km)", 100, 1000, 300, step=50)
max_dist = st.sidebar.slider("长距运输最远阈值 (km)", 0, 2000, 500, step=50, help="超过此距离即使有产能也不分配")

new_site_count = st.sidebar.slider("推荐新厂数量", 1, 100, 20)

st.sidebar.subheader("2. 距离计算接口")
gaode_key = st.sidebar.text_input("高德 Web API Key (选填)", type="password", help="填入Key可启用真实路径计算逻辑及自动行政区域识别")
use_real_dist = st.sidebar.checkbox("启用真实行车距离计算", value=False, disabled=(not gaode_key))

st.sidebar.markdown("---")
st.sidebar.info("💡 提示：系统依据'是否合供'列区分供应商，'是'为合供，'否'为非合供。")

st.title("🌍 ENV-风电塔筒供应链规划系统 V1.0")

uploaded_file = st.file_uploader("上传供需数据 (Excel)", type=['xlsx'])

if st.button("👉 加载演示数据"):
    # 模拟数据生成
    provinces = ['江苏省', '山东省', '河北省', '河南省', '四川省', '浙江省', '广东省', '湖北省', '湖南省', '安徽省']
    cities = ['南京市', '青岛市', '石家庄市', '郑州市', '成都市', '杭州市', '广州市', '武汉市', '长沙市', '合肥市']
    
    # 为项目数据添加省份和城市信息，并随机分配重要等级
    p_data = []
    for i in range(300):
        idx = i % len(provinces)
        is_important = np.random.choice(['是', '否'], p=[0.2, 0.8])
        p_data.append({
            '项目ID': f'P{i}', 
            '项目容量_MW': 200, 
            '经度': 114+np.random.randn()*5, 
            '纬度': 32+np.random.randn()*5,
            '省份': provinces[idx], # 演示数据自带省份
            '城市': cities[idx],    # 演示数据自带城市
            '行政大区': '',         # 演示数据故意留空行政大区，测试推导逻辑
            '重要等级': is_important
        })
    
    # 为工厂数据添加省份和城市信息
    f_data = []
    for i in range(25):
        idx = i % len(provinces)
        f_data.append({
            '工厂ID': f'F{i}', 
            '工厂名称': f'工厂_{i}', 
            '年产能_吨': 80000, 
            '是否合供': np.random.choice(['是']*4 + ['否']), 
            '经度': 113+np.random.randn()*5, 
            '纬度': 31+np.random.randn()*5,
            '省份': provinces[idx],
            '城市': cities[idx],
            '行政大区': '' 
        })
    df_proj = pd.DataFrame(p_data)
    df_fact = pd.DataFrame(f_data)
    run_analysis = True
elif uploaded_file:
    try:
        df_proj = pd.read_excel(uploaded_file, sheet_name='项目列表')
        df_fact = pd.read_excel(uploaded_file, sheet_name='工厂列表')
        run_analysis = True
    except Exception as e:
        st.error(f"文件读取失败: {e}")
        run_analysis = False
else:
    run_analysis = False

if run_analysis:
    st.divider()
    
    try:
        # 初始化计算引擎和地理管理器
        calc = DistanceCalculator(api_key=gaode_key, use_api=use_real_dist)
        geo_mgr = GeoCacheManager(api_key=gaode_key)
        
        analyzer = SupplyChainAnalyzer(mw_to_tons, eco_dist, max_dist, new_site_count, calc, geo_mgr)
        
        with st.spinner("正在优化供应链网络并解析地理位置..."):
            analyzer.load_data(df_proj, df_fact)
            analyzer.run_optimization()
            df_rec = analyzer.recommend_sites()
            
    except Exception as e:
        st.error(f"分析过程中出现错误: {str(e)}")
        import traceback
        st.code(traceback.format_exc())
        run_analysis = False
    
    # --- 宏观指标 ---
    st.subheader("📈 宏观供需总览")
    
    total_demand = analyzer.projects['需求_吨'].sum()
    total_capacity = analyzer.factories[analyzer.factories['是否合供'] == '是']['初始产能_吨'].sum()
    total_gap = analyzer.projects['缺口_吨'].sum()
    project_count = len(analyzer.projects)
    
    num_qualified = analyzer.factories[analyzer.factories['是否合供'] == '是'].shape[0]
    num_unqualified = analyzer.factories[analyzer.factories['是否合供'] != '是'].shape[0]
    
    m1, m2, m3, m4 = st.columns(4)
    m1.metric("项目总数", f"{project_count} 个")
    m2.metric("总需求量", f"{total_demand/10000:.1f} 万吨")
    m3.metric("有效总产能", f"{total_capacity/10000:.1f} 万吨")
    m4.metric("总缺口量", f"{total_gap/10000:.1f} 万吨")

    st.markdown("<br>", unsafe_allow_html=True)
    
    df_logs = pd.DataFrame(analyzer.logs)
    avg_dist = df_logs['运输距离_km'].mean() if not df_logs.empty else 0
    
    k1, k2, k3, k4 = st.columns(4)
    k1.metric("需求满足率", f"{analyzer.projects['已满足_吨'].sum() / total_demand:.1%}")
    k2.metric("全网平均运距", f"{int(avg_dist)} km")
    k3.metric("经济运距内占比", f"{len(df_logs[df_logs['分配阶段'].str.contains('R1')])/len(df_logs):.1%}" if not df_logs.empty else "0%")
    k4.metric("工厂数量 (合供/非合供)", f"{num_qualified} / {num_unqualified}", help="格式：合供工厂数 / 非合供工厂数")

    # ==========================================
    #  板块：⭐ 重点项目供需总览
    # ==========================================
    if '重要等级' in analyzer.projects.columns:
        imp_mask = analyzer.projects['重要等级'].astype(str).str.strip().isin(['是', 'Yes', '1', 'true', 'True'])
        imp_projs = analyzer.projects[imp_mask]
        
        if not imp_projs.empty:
            st.divider()
            st.subheader("⭐ 重点项目供需总览")
            
            imp_demand = imp_projs['需求_吨'].sum()
            imp_satisfied = imp_projs['已满足_吨'].sum()
            imp_gap = imp_projs['缺口_吨'].sum()
            imp_rate = imp_satisfied / imp_demand if imp_demand > 0 else 0
            imp_count = len(imp_projs)
            
            i1, i2, i3, i4 = st.columns(4)
            i1.metric("重点项目总数", f"{imp_count} 个")
            i2.metric("重点需求总量", f"{imp_demand/10000:.1f} 万吨")
            i3.metric("重点缺口量", f"{imp_gap/10000:.1f} 万吨", delta=f"-{imp_gap/10000:.1f} 万吨", delta_color="inverse")
            i4.metric("重点满足率", f"{imp_rate:.1%}", delta=f"{(imp_rate - (analyzer.projects['已满足_吨'].sum() / total_demand))*100:.1f}% vs 全局")

    st.divider()

    tab1, tab2, tab3 = st.tabs(["🚚 供应链全景地图", "📊 深度供需分析", "📥 结果导出"])

    # ==========================================
    #  Tab 1: 供应链全景地图
    # ==========================================
    with tab1:
        st.markdown("**图例说明：** 🔵合供工厂(色深=忙) | 🔴非合供工厂 | 🟢经济运距 | 🔴长距调货 | ⭐重点项目")
        
        fig_map = go.Figure()

        if not df_logs.empty:
            plot_logs = df_logs.sample(3000) if len(df_logs) > 3000 else df_logs
            for phase, color in [("R1_经济运距(优)", Config.COLOR_ECO_LINE), ("R2_长距调货(差)", Config.COLOR_LONG_LINE)]:
                subset = plot_logs[plot_logs['分配阶段'] == phase]
                if not subset.empty:
                    lons, lats = [], []
                    for _, row in subset.iterrows():
                        lons.extend([row['工厂经度'], row['项目经度'], None])
                        lats.extend([row['工厂纬度'], row['项目纬度'], None])
                    
                    fig_map.add_trace(go.Scattermapbox(
                        mode="lines", lon=lons, lat=lats,
                        line=dict(width=1, color=color), hoverinfo='skip', name=phase
                    ))

        met = analyzer.projects[analyzer.projects['缺口_吨'] < 1]
        unmet = analyzer.projects[analyzer.projects['缺口_吨'] >= 1]
        
        fig_map.add_trace(go.Scattermapbox(
            mode="markers", lon=met['经度'], lat=met['纬度'],
            marker=dict(size=6, color=Config.COLOR_PROJ_MET),
            name="已满足项目", hovertext=met['项目ID'].astype(str)
        ))
        fig_map.add_trace(go.Scattermapbox(
            mode="markers", lon=unmet['经度'], lat=unmet['纬度'],
            marker=dict(size=7, color=Config.COLOR_PROJ_UNMET),
            name="缺口项目", hovertext=unmet.apply(lambda x: f"{str(x['项目ID'])}: 缺{int(x['缺口_吨'])}", axis=1)
        ))

        analyzer.factories['利用率'] = analyzer.factories['已分配_吨'] / analyzer.factories['初始产能_吨']
        valid_facts = analyzer.factories[analyzer.factories['是否合供'] == '是']
        invalid_facts = analyzer.factories[analyzer.factories['是否合供'] != '是']

        if not valid_facts.empty:
            fig_map.add_trace(go.Scattermapbox(
                mode="markers", lon=valid_facts['经度'], lat=valid_facts['纬度'],
                marker=dict(
                    size=12, 
                    color=valid_facts['利用率'].values, 
                    colorscale="Blues", 
                    cmin=0, cmax=1.0,
                    showscale=True,
                    colorbar=dict(title="合供工厂<br>饱和度", x=0.02, len=0.5)
                ),
                name="合供工厂",
                text=valid_facts.apply(lambda x: f"{str(x['工厂名称'])}<br>饱和度:{x['利用率']:.0%}", axis=1).astype(str)
            ))
            
        if not invalid_facts.empty:
            fig_map.add_trace(go.Scattermapbox(
                mode="markers", lon=invalid_facts['经度'], lat=invalid_facts['纬度'],
                marker=dict(size=12, color=Config.COLOR_FACTORY_INVALID),
                name="非合供工厂", hovertext=invalid_facts['工厂名称'].astype(str)
            ))

        if 'df_rec' in locals() and not df_rec.empty:
            # 确保df_rec按推荐优先级正确排序
            df_rec_display = df_rec.sort_values('推荐优先级')
            fig_map.add_trace(go.Scattermapbox(
                mode="markers+text", lon=df_rec_display['经度'], lat=df_rec_display['纬度'],
                marker=dict(size=18, color=Config.COLOR_REC_SITE),
                text=df_rec_display['推荐优先级'].astype(str), textfont=dict(color='black', size=11),
                name="推荐新址", hovertext=df_rec_display.apply(lambda x: f"推荐{int(x['推荐优先级'])}: 覆盖{x['覆盖潜在缺口_吨']:.0f}吨", axis=1)
            ))
            
        if '重要等级' in analyzer.projects.columns:
            important_projs = analyzer.projects[analyzer.projects['重要等级'].astype(str).str.strip().isin(['是', 'Yes', '1', 'true', 'True'])]
            if not important_projs.empty:
                fig_map.add_trace(go.Scattermapbox(
                    mode="markers", lon=important_projs['经度'], lat=important_projs['纬度'],
                    marker=dict(
                        size=9,
                        color=Config.COLOR_PROJ_IMPORTANT,
                        symbol='circle',
                        opacity=0.9
                    ),
                    name="重点项目",
                    hovertext=important_projs.apply(lambda x: f"{str(x['项目ID'])} (重点)", axis=1)
                ))

        fig_map.update_layout(
            mapbox=dict(
                style="white-bg", 
                layers=[{"below": 'traces', "sourcetype": "raster", "source": [Config.GAODE_TILE_URL]}],
                center=dict(lat=36, lon=105), zoom=3.5
            ),
            margin={"r":0,"t":0,"l":0,"b":0}, height=700,
            legend=dict(x=0.85, y=0.95, bgcolor='rgba(255,255,255,0.9)', bordercolor='black', borderwidth=1)
        )
        st.plotly_chart(fig_map, use_container_width=True, config={'scrollZoom': True})

    # ==========================================
    #  Tab 2: 深度供需分析
    # ==========================================
    with tab2:
        c1, c2 = st.columns(2)
        
        with c1:
            st.subheader("🏭 重点工厂产能负荷")
            active_f = analyzer.factories[analyzer.factories['是否合供'] == '是'].copy()
            
            if not active_f.empty:
                st.metric(label="合供工厂数量", value=len(active_f))
                active_f = active_f.sort_values('利用率', ascending=False)
                
                fig_combo = make_subplots(specs=[[{"secondary_y": True}]])
                
                fig_combo.add_trace(
                    go.Bar(
                        x=active_f['工厂名称'], 
                        y=active_f['已分配_吨'], 
                        name="已分配产能(吨)",
                        marker_color=Config.COLOR_FACTORY_VALID,
                        opacity=0.7
                    ),
                    secondary_y=False
                )
                
                fig_combo.add_trace(
                    go.Scatter(
                        x=active_f['工厂名称'], 
                        y=active_f['利用率'], 
                        name="饱和率(%)",
                        mode='lines+markers',
                        line=dict(color='#E74C3C', width=2)
                    ),
                    secondary_y=True
                )
                
                fig_combo.update_yaxes(title_text="产能(吨)", secondary_y=False)
                fig_combo.update_yaxes(title_text="饱和率", tickformat='.0%', secondary_y=True, range=[0, 1.1])
                fig_combo.update_layout(
                    legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1),
                    hovermode="x unified"
                )
                st.plotly_chart(fig_combo, use_container_width=True, config={'scrollZoom': True})
            else:
                st.info("暂无合供工厂数据")

        with c2:
            st.subheader("⚖️ 区域供需平衡分析")
            
            df_p = analyzer.projects.copy()
            df_f = analyzer.factories[analyzer.factories['是否合供'] == '是'].copy()
            
            level_mode = st.radio(
                "选择聚合层级:", 
                ['区域级', '省级', '市级'], 
                horizontal=True,
                help="切换不同层级查看供需对比。数据源优先使用Excel输入，缺失部分已自动通过经纬度补全。"
            )
            
            if level_mode == '区域级':
                group_col = '行政大区'
                x_label = "行政大区"
            elif level_mode == '省级':
                group_col = '省份'
                x_label = "省份"
            else: 
                group_col = '城市'
                x_label = "城市"

            # 防御性检查：确保列存在且类型一致
            if group_col not in df_p.columns: df_p[group_col] = '未知'
            if group_col not in df_f.columns: df_f[group_col] = '未知'
            
            df_p[group_col] = df_p[group_col].fillna('未知').astype(str)
            df_f[group_col] = df_f[group_col].fillna('未知').astype(str)

            d_agg = df_p.groupby(group_col)['需求_吨'].sum()
            s_agg = df_f.groupby(group_col)['初始产能_吨'].sum()
            
            bal_df = pd.DataFrame({'需求': d_agg, '有效产能': s_agg}).fillna(0)
            bal_df = bal_df.sort_values('需求', ascending=False)
            
            if len(bal_df) > 20:
                st.caption(f"当前显示 {len(bal_df)} 个{x_label}的数据，请使用滚轮缩放查看细节。")

            fig_bal = go.Figure()
            fig_bal.add_trace(go.Bar(x=bal_df.index, y=bal_df['需求'], name='需求', marker_color=Config.COLOR_PROJ_UNMET))
            fig_bal.add_trace(go.Bar(x=bal_df.index, y=bal_df['有效产能'], name='有效产能', marker_color=Config.COLOR_FACTORY_VALID))
            fig_bal.update_layout(
                barmode='group', 
                xaxis_tickangle=-45,
                xaxis_title=x_label,
                yaxis_title="吨"
            )
            st.plotly_chart(fig_bal, use_container_width=True, config={'scrollZoom': True})

        if not df_logs.empty:
            st.subheader("📉 物流距离分布 (面积图)")
            df_logs_sorted = df_logs.sort_values('运输距离_km')
            df_logs_sorted['占比%'] = np.linspace(0, 100, len(df_logs_sorted))
            
            fig_cdf = px.area(df_logs_sorted, x='运输距离_km', y='占比%', 
                              color_discrete_sequence=['#8E44AD'])
            
            fig_cdf.add_vline(x=Config.TORTUOSITY_FACTOR, line_dash="dash", line_color="green", annotation_text="直线修正基准")
            fig_cdf.add_vline(x=eco_dist, line_dash="dash", line_color=Config.COLOR_ECO_LINE, annotation_text="经济运距")
            
            fig_cdf.update_layout(yaxis_title="累积百分比 (%)", xaxis_title="公里 (km)")
            st.plotly_chart(fig_cdf, use_container_width=True, config={'scrollZoom': True})

        # 区域供应链饱和度与框采建议
        st.markdown("### 🔍 区域供应链饱和度与框采建议")
        
        # 获取饱和度分析数据
        saturation_data = analyzer.analyze_saturation()
        
        # 筛选器
        view_level = st.radio("查看层级", ['区域级', '省级'], horizontal=True)
        view_df = saturation_data[saturation_data['层级'] == view_level].copy()
        
        # 格式化展示
        display_df = view_df[['区域名称', '需求_吨', '初始产能_吨', '已分配_吨', '缺口_吨', '供应链饱和度', '决策建议']].copy()
        
        # 使用Pandas Styler进行着色，直观展示高饱和区域
        def highlight_saturation(s):
            if s >= 0.8: return 'background-color: #ffcccc; color: red; font-weight: bold' # 红底
            elif s >= 0.5: return 'background-color: #e6f7ff' # 蓝底
            else: return 'background-color: #d9f7be' # 绿底

        st.dataframe(
            display_df.style.format({
                "需求_吨": "{:,.0f}", "初始产能_吨": "{:,.0f}", "已分配_吨": "{:,.0f}", "缺口_吨": "{:,.0f}",
                "供应链饱和度": "{:.1%}"
            }).applymap(highlight_saturation, subset=['供应链饱和度']),
            use_container_width=True,
            height=500
        )
        
        st.info("💡 **策略说明**：饱和度 > 80% 建议提前锁定（框采）；< 50% 建议市场竞价。")

    # ==========================================
    #  Tab 3: 结果导出
    # ==========================================
    with tab3:
        st.subheader("📥 企业级分析报告导出")
        
        # 企业级分析报告（含仪表板和样式）
        try:
            with st.spinner("正在生成企业级分析报告..."):
                report_data = analyzer.generate_report(df_rec if 'df_rec' in locals() else None)
                
            st.download_button(
                label="🚀 下载企业级分析报告",
                data=report_data,
                file_name="风电塔筒供应链_智能决策报告.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                help="包含供需深度分析、决策驾驶舱、推荐选址等完整内容，带有专业格式和仪表板"
            )
            
            st.info("💡 企业级报告包含：管理驾驶舱、供需深度分析、决策建议、条件格式和可视化图表")
            
        except Exception as e:
            st.error(f"生成企业级报告时出错: {str(e)}")
        
        st.markdown("---")
        
        # 保留原有的基础导出功能
        st.subheader("📊 基础数据导出")
        output = io.BytesIO()
        with pd.ExcelWriter(output, engine='openpyxl') as writer:
            if 'df_rec' in locals() and not df_rec.empty: df_rec.to_excel(writer, sheet_name='推荐选址', index=False)
            analyzer.factories.to_excel(writer, sheet_name='工厂状态', index=False)
            analyzer.projects.to_excel(writer, sheet_name='项目状态', index=False)
            if not df_logs.empty: pd.DataFrame(analyzer.logs).to_excel(writer, sheet_name='物流明细', index=False)

        st.download_button(
            label="📥 下载基础分析数据",
            data=output.getvalue(),
            file_name="供应链分析报告.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            help="包含原始数据表格，适合进一步自定义分析"
        )