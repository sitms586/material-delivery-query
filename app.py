import pandas as pd
import streamlit as st
from datetime import datetime
import os
from pathlib import Path

# ==================== 配置 ====================
DATA_DIR = Path("data")
UPLOAD_DIR = DATA_DIR / "uploads"
UPLOAD_DIR.mkdir(parents=True, exist_ok=True)

# ==================== 数据加载函数 ====================
@st.cache_data(ttl=300)
def load_order_data():
    """加载中转订单数据"""
    file_path = DATA_DIR / "中转订单数据.xlsx"
    if not file_path.exists():
        return pd.DataFrame(), pd.DataFrame()
    
    df = pd.read_excel(file_path)
    
    # 筛选条件
    filtered_df = df[
        (df['订单状态'] == '发布') &
        (df['特殊用途'] == 5003) &
        (df['到货方'] == '东部物流中心') &
        (df['到货仓库'].isin(['中心库', '标准件库']))
    ].copy()
    
    # 按物料号汇总订单数量
    order_summary = filtered_df.groupby('物料号').agg({
        '订单数量': 'sum',
        '要求到货时间': ['min', 'max'],
        '物料名称': 'first'
    }).reset_index()
    order_summary.columns = ['物料号', '订单总量', '最早要求到货', '最晚要求到货', '物料名称']
    
    return filtered_df, order_summary

@st.cache_data(ttl=300)
def load_advance_delivery():
    """加载提前交付明细"""
    file_path = DATA_DIR / "提前交付明细.xlsx"
    if not file_path.exists():
        return pd.DataFrame()
    
    df = pd.read_excel(file_path)
    df['类型'] = '提前交付'
    df['交付日期'] = pd.NaT
    df['交货单号'] = '提前交付'
    return df

@st.cache_data(ttl=300)
def load_daily_deliveries():
    """加载所有每日交货单"""
    files = list(DATA_DIR.glob("f262*.xlsx")) + list(DATA_DIR.glob("f262*.xls"))
    if not files:
        return pd.DataFrame()
    
    all_deliveries = []
    for file in files:
        try:
            df = pd.read_excel(file)
            # 提取关键字段
            delivery = df[['物料编码', '数量', '计划生产日期', '标识卡号']].copy()
            delivery.columns = ['物料号', '数量', '计划生产日期', '交货单号']
            delivery['类型'] = '每日交货'
            delivery['交付日期'] = delivery['计划生产日期']
            all_deliveries.append(delivery)
        except Exception as e:
            st.warning(f"读取文件 {file.name} 失败: {e}")
    
    if all_deliveries:
        return pd.concat(all_deliveries, ignore_index=True)
    return pd.DataFrame()

@st.cache_data(ttl=300)
def load_production_plan():
    """加载生产计划"""
    file_path = DATA_DIR / "生产计划.xlsx"
    if not file_path.exists():
        return pd.DataFrame()
    
    df = pd.read_excel(file_path)
    # 重命名列
    plan = df[['零件号', '订单数量', '入库日期', '生产班组']].copy()
    plan.columns = ['物料号', '生产数量', '入库日期', '生产班组']
    return plan

# ==================== 查询函数 ====================
def query_material_orders(material_no, order_df, order_summary):
    """查询物料订单（按日汇总）"""
    material_orders = order_df[order_df['物料号'] == material_no].copy()
    summary = order_summary[order_summary['物料号'] == material_no]
    
    # 按日汇总订单数量
    if not material_orders.empty:
        # 提取日期部分
        material_orders['日期'] = pd.to_datetime(material_orders['要求到货时间']).dt.date
        # 按日期汇总数量
        daily_summary = material_orders.groupby(['物料号', '日期'])['订单数量'].sum().reset_index()
        daily_summary.columns = ['物料号', '日期', '数量']
        daily_summary = daily_summary.sort_values('日期')
    else:
        daily_summary = pd.DataFrame(columns=['物料号', '日期', '数量'])
    
    return daily_summary, summary

def query_material_deliveries(material_no, advance_df, daily_df):
    """查询物料交货单（按日汇总）"""
    advance_deliveries = advance_df[advance_df['物料号'] == material_no]
    daily_deliveries = daily_df[daily_df['物料号'] == material_no].copy()
    
    # 按日汇总每日交货数量
    if not daily_deliveries.empty:
        # 提取日期部分
        daily_deliveries['日期'] = pd.to_datetime(daily_deliveries['计划生产日期']).dt.date
        # 按日期汇总数量
        daily_summary = daily_deliveries.groupby(['物料号', '日期'])['数量'].sum().reset_index()
        daily_summary.columns = ['物料号', '日期', '数量']
        daily_summary = daily_summary.sort_values('日期')
    else:
        daily_summary = pd.DataFrame(columns=['物料号', '日期', '数量'])
    
    return advance_deliveries, daily_summary

def query_production_plan(material_no, plan_df):
    """查询物料生产计划"""
    return plan_df[plan_df['物料号'] == material_no]

def calculate_delivery_progress(material_no, order_summary, advance_df, daily_df):
    """计算交付进度"""
    # 获取订单总量
    order_total = 0
    if not order_summary.empty:
        order_total = order_summary.iloc[0]['订单总量']
    
    # 获取交付总量
    advance_total = advance_df[advance_df['物料号'] == material_no]['数量'].sum()
    daily_total = daily_df[daily_df['物料号'] == material_no]['数量'].sum()
    delivery_total = advance_total + daily_total
    
    # 计算差异
    difference = delivery_total - order_total
    
    # 判断状态
    if difference > 0:
        status = f"超交 {difference}"
        status_color = "🟢"
    elif difference < 0:
        status = f"欠交 {-difference}"
        status_color = "🔴"
    else:
        status = "正常"
        status_color = "🟡"
    
    return {
        'order_total': order_total,
        'advance_total': advance_total,
        'daily_total': daily_total,
        'delivery_total': delivery_total,
        'difference': difference,
        'status': status,
        'status_color': status_color,
        'progress': (delivery_total / order_total * 100) if order_total > 0 else 0
    }

# ==================== 文件上传处理 ====================
def save_uploaded_file(uploaded_file):
    """保存上传的文件"""
    file_path = UPLOAD_DIR / uploaded_file.name
    with open(file_path, "wb") as f:
        f.write(uploaded_file.getbuffer())
    return file_path

def process_uploaded_files():
    """处理上传的文件并移动到数据目录"""
    # 移动中转订单数据
    order_file = UPLOAD_DIR / "中转订单数据.xlsx"
    if order_file.exists():
        order_file.replace(DATA_DIR / "中转订单数据.xlsx")
    
    # 移动提前交付明细
    advance_file = UPLOAD_DIR / "提前交付明细.xlsx"
    if advance_file.exists():
        advance_file.replace(DATA_DIR / "提前交付明细.xlsx")
    
    # 移动生产计划
    plan_file = UPLOAD_DIR / "生产计划.xlsx"
    if plan_file.exists():
        plan_file.replace(DATA_DIR / "生产计划.xlsx")
    
    # 移动每日交货单（f262开头）
    for f262_file in UPLOAD_DIR.glob("f262*.xlsx"):
        f262_file.replace(DATA_DIR / f262_file.name)

# ==================== 主应用 ====================
def main():
    st.set_page_config(
        page_title="物料交付进度查询系统",
        page_icon="📊",
        layout="wide",
        initial_sidebar_state="expanded"
    )
    
    st.title("📊 物料交付进度查询系统")
    st.markdown("---")
    
    # 侧边栏导航
    page = st.sidebar.radio(
        "选择功能",
        ["数据查询", "数据管理"],
        label_visibility="collapsed"
    )
    
    # ==================== 数据查询页面 ====================
    if page == "数据查询":
        st.subheader("物料查询")
        
        # 加载数据
        order_df, order_summary = load_order_data()
        advance_df = load_advance_delivery()
        daily_df = load_daily_deliveries()
        plan_df = load_production_plan()
        
        # 检查数据是否加载
        if order_df.empty:
            st.warning("⚠️ 请先在'数据管理'页面上传中转订单数据")
            return
        
        # 物料号输入（支持下拉选择）
        material_list = sorted(order_summary['物料号'].unique().tolist())
        material_no = st.selectbox(
            "选择或输入物料号",
            options=material_list,
            index=None,
            placeholder="请选择物料号..."
        )
        
        # 日期筛选（可选）
        st.markdown("**日期筛选（可选）**")
        col1, col2 = st.columns(2)
        with col1:
            start_date = st.date_input("开始日期", value=None, key="start_date")
        with col2:
            end_date = st.date_input("结束日期", value=None, key="end_date")
        
        # 查询按钮
        if st.button("🔍 查询", type="primary", use_container_width=True):
            if material_no:
                # 查询订单
                daily_orders, order_info = query_material_orders(material_no, order_df, order_summary)
                
                # 查询交货单
                advance_deliveries, daily_deliveries = query_material_deliveries(material_no, advance_df, daily_df)
                
                # 查询生产计划
                production_plan = query_production_plan(material_no, plan_df)
                
                # 计算交付进度
                progress = calculate_delivery_progress(material_no, order_info, advance_df, daily_df)
                
                # 显示结果
                st.markdown("---")
                st.subheader(f"查询结果：{material_no}")
                if not order_info.empty:
                    material_name = order_info.iloc[0]['物料名称']
                    st.caption(f"物料名称：{material_name}")
                
                # 交付进度概览
                st.markdown("### 交付进度")
                col1, col2, col3, col4 = st.columns(4)
                with col1:
                    st.metric("订单总量", f"{progress['order_total']}", help="订单总需求数量")
                with col2:
                    st.metric("提前交付", f"{progress['advance_total']}", help="提前交付数量")
                with col3:
                    st.metric("每日交货", f"{progress['daily_total']}", help="每日交货数量")
                with col4:
                    st.metric(f"累计交付 {progress['status_color']}", 
                             f"{progress['delivery_total']}", 
                             progress['status'],
                             help=f"差异：{progress['difference']}")
                
                # 进度条
                st.progress(min(progress['progress'] / 100, 1.0))
                st.caption(f"交付完成率：{progress['progress']:.1f}%")
                
                # 订单信息（按日汇总）
                st.markdown("---")
                st.markdown("### 📋 订单信息（按日汇总）")
                if not daily_orders.empty:
                    # 应用日期筛选
                    filtered_orders = daily_orders.copy()
                    if start_date:
                        filtered_orders = filtered_orders[filtered_orders['日期'] >= start_date]
                    if end_date:
                        filtered_orders = filtered_orders[filtered_orders['日期'] <= end_date]
                    
                    if not filtered_orders.empty:
                        filtered_orders['日期'] = filtered_orders['日期'].astype(str)
                        st.dataframe(filtered_orders, use_container_width=True, hide_index=True)
                    else:
                        st.info("选定日期范围内无订单记录")
                else:
                    st.info("暂无订单信息")
                
                # 交货单信息（按日汇总）
                st.markdown("---")
                st.markdown("### 🚚 交货单信息（按日汇总）")
                
                # 提前交付（只显示总量）
                if not advance_deliveries.empty:
                    advance_total = advance_deliveries['数量'].sum()
                    st.info(f"提前交付总量：{advance_total}")
                
                # 每日交货（按日汇总）
                if not daily_deliveries.empty:
                    # 应用日期筛选
                    filtered_daily = daily_deliveries.copy()
                    if start_date:
                        filtered_daily = filtered_daily[filtered_daily['日期'] >= start_date]
                    if end_date:
                        filtered_daily = filtered_daily[filtered_daily['日期'] <= end_date]
                    
                    if not filtered_daily.empty:
                        filtered_daily['日期'] = filtered_daily['日期'].astype(str)
                        st.dataframe(filtered_daily, use_container_width=True, hide_index=True)
                    else:
                        st.info("选定日期范围内无交货记录")
                
                if advance_deliveries.empty and daily_deliveries.empty:
                    st.info("暂无交货单信息")
                
                # 生产计划
                st.markdown("---")
                st.markdown("### 🏭 生产计划")
                if not production_plan.empty:
                    display_plan = production_plan[['物料号', '生产数量', '入库日期', '生产班组']].copy()
                    display_plan['入库日期'] = pd.to_datetime(display_plan['入库日期']).dt.strftime('%Y-%m-%d')
                    st.dataframe(display_plan, use_container_width=True, hide_index=True)
                else:
                    st.info("暂无生产计划")
                
                # 下载按钮
                st.markdown("---")
                col1, col2, col3 = st.columns(3)
                with col1:
                    if not daily_orders.empty:
                        csv = daily_orders.to_csv(index=False, encoding='utf-8-sig')
                        st.download_button(
                            label="📥 下载订单",
                            data=csv,
                            file_name=f"{material_no}_订单.csv",
                            mime="text/csv"
                        )
                with col2:
                    if not daily_deliveries.empty:
                        csv = daily_deliveries.to_csv(index=False, encoding='utf-8-sig')
                        st.download_button(
                            label="📥 下载交货单",
                            data=csv,
                            file_name=f"{material_no}_交货单.csv",
                            mime="text/csv"
                        )
                with col3:
                    if not production_plan.empty:
                        csv = production_plan.to_csv(index=False, encoding='utf-8-sig')
                        st.download_button(
                            label="📥 下载生产计划",
                            data=csv,
                            file_name=f"{material_no}_生产计划.csv",
                            mime="text/csv"
                        )
            else:
                st.warning("⚠️ 请选择物料号")
    
    # ==================== 数据管理页面 ====================
    elif page == "数据管理":
        st.subheader("数据上传与管理")
        
        st.markdown("### 📤 上传数据文件")
        st.info("请上传以下文件，然后点击'刷新数据'")
        
        col1, col2 = st.columns(2)
        
        with col1:
            st.markdown("#### 必需文件")
            order_file = st.file_uploader(
                "中转订单数据",
                type=['xlsx', 'xls'],
                key="order_file"
            )
            if order_file:
                save_uploaded_file(order_file)
                st.success(f"✅ 已上传：{order_file.name}")
            
            advance_file = st.file_uploader(
                "提前交付明细",
                type=['xlsx', 'xls'],
                key="advance_file"
            )
            if advance_file:
                save_uploaded_file(advance_file)
                st.success(f"✅ 已上传：{advance_file.name}")
        
        with col2:
            plan_file = st.file_uploader(
                "生产计划",
                type=['xlsx', 'xls'],
                key="plan_file"
            )
            if plan_file:
                save_uploaded_file(plan_file)
                st.success(f"✅ 已上传：{plan_file.name}")
            
            delivery_files = st.file_uploader(
                "每日交货单（f262开头，支持多文件）",
                type=['xlsx', 'xls'],
                accept_multiple_files=True,
                key="delivery_files"
            )
            if delivery_files:
                for f in delivery_files:
                    save_uploaded_file(f)
                st.success(f"✅ 已上传 {len(delivery_files)} 个交货单文件")
        
        st.markdown("---")
        
        # 刷新数据按钮
        if st.button("🔄 刷新数据", type="primary", use_container_width=True):
            with st.spinner("正在处理数据..."):
                process_uploaded_files()
                st.cache_data.clear()
                st.success("✅ 数据已刷新！请切换到'数据查询'页面查询")
        
        st.markdown("---")
        
        # 显示当前数据文件
        st.markdown("### 📁 当前数据文件")
        
        files_info = []
        
        # 中转订单数据
        order_file = DATA_DIR / "中转订单数据.xlsx"
        if order_file.exists():
            mtime = datetime.fromtimestamp(order_file.stat().st_mtime)
            size = order_file.stat().st_size / 1024  # KB
            files_info.append({
                "文件名": "中转订单数据.xlsx",
                "大小": f"{size:.1f} KB",
                "更新时间": mtime.strftime('%Y-%m-%d %H:%M:%S'),
                "状态": "✅"
            })
        else:
            files_info.append({
                "文件名": "中转订单数据.xlsx",
                "大小": "-",
                "更新时间": "-",
                "状态": "❌"
            })
        
        # 提前交付明细
        advance_file = DATA_DIR / "提前交付明细.xlsx"
        if advance_file.exists():
            mtime = datetime.fromtimestamp(advance_file.stat().st_mtime)
            size = advance_file.stat().st_size / 1024
            files_info.append({
                "文件名": "提前交付明细.xlsx",
                "大小": f"{size:.1f} KB",
                "更新时间": mtime.strftime('%Y-%m-%d %H:%M:%S'),
                "状态": "✅"
            })
        else:
            files_info.append({
                "文件名": "提前交付明细.xlsx",
                "大小": "-",
                "更新时间": "-",
                "状态": "❌"
            })
        
        # 生产计划
        plan_file = DATA_DIR / "生产计划.xlsx"
        if plan_file.exists():
            mtime = datetime.fromtimestamp(plan_file.stat().st_mtime)
            size = plan_file.stat().st_size / 1024
            files_info.append({
                "文件名": "生产计划.xlsx",
                "大小": f"{size:.1f} KB",
                "更新时间": mtime.strftime('%Y-%m-%d %H:%M:%S'),
                "状态": "✅"
            })
        else:
            files_info.append({
                "文件名": "生产计划.xlsx",
                "大小": "-",
                "更新时间": "-",
                "状态": "❌"
            })
        
        # 每日交货单
        delivery_files = list(DATA_DIR.glob("f262*.xlsx"))
        if delivery_files:
            for df in delivery_files:
                mtime = datetime.fromtimestamp(df.stat().st_mtime)
                size = df.stat().st_size / 1024
                files_info.append({
                    "文件名": df.name,
                    "大小": f"{size:.1f} KB",
                    "更新时间": mtime.strftime('%Y-%m-%d %H:%M:%S'),
                    "状态": "✅"
                })
        else:
            files_info.append({
                "文件名": "f262*.xlsx",
                "大小": "-",
                "更新时间": "-",
                "状态": "❌"
            })
        
        # 显示文件列表
        st.dataframe(pd.DataFrame(files_info), use_container_width=True, hide_index=True)
        
        # 清除缓存按钮
        st.markdown("---")
        if st.button("🗑️ 清除缓存", use_container_width=True):
            st.cache_data.clear()
            st.success("✅ 缓存已清除")

if __name__ == "__main__":
    main()