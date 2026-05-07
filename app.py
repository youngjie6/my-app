import streamlit as st
st.set_page_config(initial_sidebar_state="collapsed")
import streamlit as st
import pandas as pd
import io
import plotly.graph_objects as go
import plotly.express as px

st.set_page_config(
    page_title="数智化小工具-工单",
    layout="wide",
    initial_sidebar_state="collapsed"
)

st.markdown("""
<style>
    .stApp { background-color: #f8fafc; }
    .main-header {
        background: linear-gradient(135deg, #1e3a8a 0%, #3b82f6 100%);
        color: white; padding: 1rem; border-radius: 8px; margin-bottom: 1rem;
    }
    .filter-bar {
        background-color: white; padding: 1rem; border-radius: 8px;
        box-shadow: 0 2px 4px rgba(0,0,0,0.1); margin-bottom: 1rem;
    }
    .tab-content {
        background-color: white; padding: 1rem; border-radius: 8px;
        box-shadow: 0 2px 4px rgba(0,0,0,0.1);
    }
</style>
""", unsafe_allow_html=True)

def get_rating(value):
    if pd.isna(value): return "未知"
    value = float(value) if pd.notna(value) else 0
    if value >= 95: return "优秀"
    elif value >= 90: return "良好"
    elif value >= 85: return "一般"
    else: return "待提升"

def find_column(df, possible_names):
    for name in possible_names:
        if name in df.columns:
            return name
    return None

def init_session_state():
    if 'selected_city' not in st.session_state:
        st.session_state.selected_city = ''
    if 'selected_attr' not in st.session_state:
        st.session_state.selected_attr = ''
    if 'selected_admin' not in st.session_state:
        st.session_state.selected_admin = ''
    if 'show_data' not in st.session_state:
        st.session_state.show_data = False
    if 'prev_city' not in st.session_state:
        st.session_state.prev_city = ''
    if 'prev_attr' not in st.session_state:
        st.session_state.prev_attr = ''
    if 'prev_admin' not in st.session_state:
        st.session_state.prev_admin = ''

def reset_filters():
    st.session_state.selected_city = ''
    st.session_state.selected_attr = ''
    st.session_state.selected_admin = ''
    st.session_state.show_data = False
    st.session_state.prev_city = ''
    st.session_state.prev_attr = ''
    st.session_state.prev_admin = ''

def translate_attr(value):
    if pd.isna(value):
        return value
    value = str(value).strip()
    if value == 'ZY':
        return '自营'
    return value

def get_attr_from_admin(admin_value):
    if admin_value == '' or admin_value == '整体':
        return '整体'
    admin_str = str(admin_value)
    if '京北方' in admin_str:
        return '京北方'
    elif '博岳' in admin_str:
        return '河北博岳'
    else:
        return '自营'

def get_admin_options_by_city(city_value, admin_groups):
    if city_value == '' or city_value == '整体':
        return ['', '整体'] + admin_groups
    elif city_value == '成都':
        return ['', '整体'] + [g for g in admin_groups if g.startswith('成都')]
    elif city_value == '合肥':
        return ['', '整体'] + [g for g in admin_groups if g.startswith('合肥')]
    return ['', '整体'] + admin_groups

selected_page = st.session_state.get('selected_page', 'fcr')

col1, col2 = st.columns(2)
with col1:
    if st.button('一次性解决率分析', key='btn_fcr', use_container_width=True,
                help='上传包含话务数据的Excel文件'):
        st.session_state.selected_page = 'fcr'
        st.rerun()
with col2:
    if st.button('协商还款工单占比分析', key='btn_workorder', use_container_width=True,
                help='上传包含工单数据的Excel文件'):
        st.session_state.selected_page = 'workorder'
        st.rerun()

if selected_page == 'fcr':
    uploaded_file = st.file_uploader("上传一次性解决率数据 Excel 文件", type=["xlsx", "xls"], key='fcr_uploader')
    
    if uploaded_file:
        all_data = pd.read_excel(uploaded_file, header=None)
        report_date = all_data.iloc[2, 3] if not pd.isna(all_data.iloc[2, 3]) else "未知日期"

        df = pd.read_excel(uploaded_file, skiprows=3, header=0)
        df = df.dropna(axis=1, how='all')
        df = df.dropna(axis=0, how='all')
        df.columns = [col.strip().replace('\n', '').replace('\r', '') if isinstance(col, str) else col for col in df.columns]
        st.session_state["fcr_data"] = df
        st.session_state["fcr_report_date"] = report_date
    elif "fcr_data" in st.session_state:
        df = st.session_state["fcr_data"]
        report_date = st.session_state.get("fcr_report_date", "未知日期")
    else:
        df = None
        report_date = "未知日期"
    
    if df is not None:

        column_mapping = {
            '日期': ['日期', '报表日期', '统计日期'],
            '员工属性': ['员工属性', '属性', '员工类型'],
            '行政组别': ['行政组别', '行政组', '组别'],
            '一次性解决率(%)': ['一次性解决率(%)', '一次性解决率', 'FCR率', '一次性解决率 (%)', '一次性解决率%'],
            '话务接听量(总)': ['话务接听量(总)', '话务接听量', '接听量', '话务量', '总接听量', '电话/交互量', '交互量', '电话量', '呼入量'],
            '工单生成数': ['工单生成数', '工单量', '生成工单数']
        }

        for standard_name, possible_names in column_mapping.items():
            actual_col = find_column(df, possible_names)
            if actual_col and actual_col != standard_name:
                df = df.rename(columns={actual_col: standard_name})

        if '行政组别' in df.columns:
            df = df[
                (df['行政组别'].astype(str).str.startswith('成都') | df['行政组别'].astype(str).str.startswith('合肥')) &
                (df['行政组别'].astype(str).str.contains('普金') | df['行政组别'].astype(str).str.contains('白金') | 
                 df['行政组别'].astype(str).str.contains('京北方') | df['行政组别'].astype(str).str.contains('博岳'))
            ]
            
            df['城市'] = df['行政组别'].astype(str).apply(lambda x:
                '成都' if x.startswith('成都') else
                '合肥' if x.startswith('合肥') else '未知')
        else:
            df['城市'] = '未知'

        if '话务接听量(总)' in df.columns:
            df['话务接听量(总)'] = pd.to_numeric(df['话务接听量(总)'], errors='coerce')
            df = df[df['话务接听量(总)'] > 0]

        if '员工属性' in df.columns:
            df['员工属性'] = df['员工属性'].apply(translate_attr)

        if '一次性解决率(%)' in df.columns:
            df['一次性解决率'] = pd.to_numeric(df['一次性解决率(%)'].astype(str).str.replace('%', ''), errors='coerce')
            df['一次性解决率'] = df['一次性解决率'].apply(lambda x: x * 100 if pd.notna(x) and x < 10 else x)

        if '登记率' in df.columns:
            df['登记率'] = pd.to_numeric(df['登记率'].astype(str).str.replace('%', ''), errors='coerce')
            df['登记率'] = df['登记率'].apply(lambda x: x * 100 if pd.notna(x) and x < 10 else x)

        init_session_state()

        st.markdown("""
        <div class="main-header">
            <h1>数智化小工具-工单</h1>
        </div>
        """, unsafe_allow_html=True)

        st.markdown('<div class="filter-bar">', unsafe_allow_html=True)
        col1, col2, col3 = st.columns(3)

        admin_groups = sorted(df['行政组别'].dropna().unique().tolist()) if '行政组别' in df.columns else []

        with col1:
            city_options = ['', '整体'] + sorted(df['城市'].dropna().unique().tolist())
            st.session_state.selected_city = st.selectbox('城市', city_options, 
                                                         index=city_options.index(st.session_state.selected_city) 
                                                         if st.session_state.selected_city in city_options else 0)

        admin_options = get_admin_options_by_city(st.session_state.selected_city, admin_groups)
        
        with col3:
            if st.session_state.prev_city != st.session_state.selected_city:
                st.session_state.selected_admin = '整体' if admin_options else ''
                st.session_state.prev_city = st.session_state.selected_city
            
            st.session_state.selected_admin = st.selectbox('行政组别', admin_options,
                                                          index=admin_options.index(st.session_state.selected_admin) 
                                                          if st.session_state.selected_admin in admin_options else 0)

        with col2:
            attr_options = ['', '整体', '自营', '京北方', '河北博岳']
            
            if st.session_state.prev_admin != st.session_state.selected_admin:
                new_attr = get_attr_from_admin(st.session_state.selected_admin)
                if new_attr:
                    st.session_state.selected_attr = new_attr
                st.session_state.prev_admin = st.session_state.selected_admin
            
            st.session_state.selected_attr = st.selectbox('员工属性', attr_options,
                                                         index=attr_options.index(st.session_state.selected_attr) 
                                                         if st.session_state.selected_attr in attr_options else 0)

        button_col1, button_col2 = st.columns([1, 1])
        with button_col1:
            query_btn = st.button('查询', key='query_btn', use_container_width=True)
        with button_col2:
            reset_btn = st.button('重置', key='reset_btn', use_container_width=True)

        st.markdown('</div>', unsafe_allow_html=True)

        if query_btn:
            st.session_state.show_data = True

        if reset_btn:
            reset_filters()

        if st.session_state.show_data:
            filtered_df = df.copy()

            if st.session_state.selected_city != '' and st.session_state.selected_city != '整体':
                filtered_df = filtered_df[filtered_df['城市'] == st.session_state.selected_city]

            if st.session_state.selected_attr != '' and st.session_state.selected_attr != '整体' and '员工属性' in df.columns:
                filtered_df = filtered_df[filtered_df['员工属性'] == st.session_state.selected_attr]

            if st.session_state.selected_admin != '' and st.session_state.selected_admin != '整体' and '行政组别' in df.columns:
                filtered_df = filtered_df[filtered_df['行政组别'] == st.session_state.selected_admin]

            if '一次性解决率' in filtered_df.columns:
                filtered_df['评级'] = filtered_df['一次性解决率'].apply(get_rating)

            tab1, tab2, tab3 = st.tabs(['人员维度分析', '班组团队维度分析', '登记率分析'])

            with tab1:
                st.markdown('<div class="tab-content">', unsafe_allow_html=True)

                st.subheader('员工一次性解决率排行榜')
                ranking_cols = ['工号', '员工姓名', '行政组别', '员工属性', '一次性解决率', '评级']
                ranking_cols = [col for col in ranking_cols if col in filtered_df.columns]
                ranking_df = filtered_df[ranking_cols].copy()
                ranking_df['一次性解决率'] = ranking_df['一次性解决率'].apply(lambda x: f"{x:.2f}%" if pd.notna(x) else '')
                ranking_df = ranking_df.sort_values('一次性解决率', ascending=False).reset_index(drop=True)
                ranking_df.index += 1
                
                def highlight_rating(row):
                    if '评级' in row and row['评级'] == '待提升':
                        return ['background-color: #fef2f2; color: #dc2626; font-weight: bold'] * len(row)
                    return [''] * len(row)
                
                st.dataframe(ranking_df.style.apply(highlight_rating, axis=1), use_container_width=True)

                output = io.BytesIO()
                writer = pd.ExcelWriter(output, engine='openpyxl')
                export_ranking = ranking_df.copy()
                export_ranking.to_excel(writer, index=False, sheet_name='员工排行榜')
                writer.close()
                output.seek(0)
                st.download_button(label='导出员工排行榜', data=output,
                                  file_name='员工一次性解决率排行榜.xlsx',
                                  mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')

                st.markdown('---')
                st.subheader('员工属性对比表')
                if '员工属性' in filtered_df.columns and '城市' in filtered_df.columns:
                    result_data = []
                    
                    if st.session_state.selected_city == '' or st.session_state.selected_city == '整体':
                        cities = ['成都', '合肥']
                    else:
                        cities = [st.session_state.selected_city]
                    
                    for city in cities:
                        city_df = filtered_df[filtered_df['城市'] == city]
                        city_total = len(city_df)
                        city_avg = city_df['一次性解决率'].mean()
                        
                        result_data.append({
                            '层级': city,
                            '有效人数': city_total,
                            '平均一次性解决率(%)': f"{city_avg:.2f}%" if pd.notna(city_avg) else ''
                        })
                        
                        for attr in ['自营', '京北方', '河北博岳']:
                            attr_df = city_df[city_df['员工属性'] == attr]
                            attr_count = len(attr_df)
                            attr_avg = attr_df['一次性解决率'].mean()
                            
                            result_data.append({
                                '层级': f'　├─ {attr}',
                                '有效人数': attr_count,
                                '平均一次性解决率(%)': f"{attr_avg:.2f}%" if pd.notna(attr_avg) else ''
                            })
                    
                    attr_stats = pd.DataFrame(result_data)
                    
                    def highlight_city(row):
                        if not row['层级'].startswith('　'):
                            return ['background-color: #f0f9ff; font-weight: 600'] * len(row)
                        return [''] * len(row)
                    
                    st.dataframe(attr_stats.style.apply(highlight_city, axis=1), use_container_width=True)

                    output2 = io.BytesIO()
                    writer2 = pd.ExcelWriter(output2, engine='openpyxl')
                    export_attr = attr_stats.copy()
                    export_attr.to_excel(writer2, index=False, sheet_name='属性对比')
                    writer2.close()
                    output2.seek(0)
                    st.download_button(label='导出员工属性对比表', data=output2,
                                      file_name='员工属性对比表.xlsx',
                                      mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')

                st.markdown('</div>', unsafe_allow_html=True)

            with tab2:
                st.markdown('<div class="tab-content">', unsafe_allow_html=True)

                st.subheader('城市团队对比表')
                count_col = '员工姓名' if '员工姓名' in filtered_df.columns else filtered_df.columns[0]
                city_stats = filtered_df.groupby('城市').agg(
                    人数=(count_col, 'count'),
                    平均解决率=('一次性解决率', 'mean'),
                    最高=('一次性解决率', 'max'),
                    最低=('一次性解决率', 'min')
                ).reset_index()
                city_stats['平均解决率'] = city_stats['平均解决率'].apply(lambda x: f"{x:.2f}%" if pd.notna(x) else '')
                city_stats['最高'] = city_stats['最高'].apply(lambda x: f"{x:.2f}%" if pd.notna(x) else '')
                city_stats['最低'] = city_stats['最低'].apply(lambda x: f"{x:.2f}%" if pd.notna(x) else '')
                
                st.dataframe(city_stats, use_container_width=True)

                output4 = io.BytesIO()
                writer4 = pd.ExcelWriter(output4, engine='openpyxl')
                export_city = city_stats.copy()
                export_city.to_excel(writer4, index=False, sheet_name='城市对比')
                writer4.close()
                output4.seek(0)
                st.download_button(label='导出城市团队对比表', data=output4,
                                  file_name='城市团队对比表.xlsx',
                                  mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')

                st.markdown('---')
                st.subheader('行政组别统计表')
                if '行政组别' in filtered_df.columns:
                    count_col = '员工姓名' if '员工姓名' in filtered_df.columns else filtered_df.columns[0]
                    admin_stats = filtered_df.groupby('行政组别').agg(
                        人数=(count_col, 'count'),
                        平均解决率=('一次性解决率', 'mean'),
                        最高=('一次性解决率', 'max'),
                        最低=('一次性解决率', 'min'),
                        优秀人数=('评级', lambda x: (x == '优秀').sum())
                    ).reset_index()
                    admin_stats['平均解决率'] = admin_stats['平均解决率'].apply(lambda x: f"{x:.2f}%" if pd.notna(x) else '')
                    admin_stats['最高'] = admin_stats['最高'].apply(lambda x: f"{x:.2f}%" if pd.notna(x) else '')
                    admin_stats['最低'] = admin_stats['最低'].apply(lambda x: f"{x:.2f}%" if pd.notna(x) else '')
                    admin_stats = admin_stats.sort_values('平均解决率', ascending=False).reset_index(drop=True)
                    admin_stats['排名'] = admin_stats.index + 1
                    
                    st.dataframe(admin_stats, use_container_width=True)

                    output5 = io.BytesIO()
                    writer5 = pd.ExcelWriter(output5, engine='openpyxl')
                    export_admin = admin_stats.copy()
                    export_admin.to_excel(writer5, index=False, sheet_name='行政组别')
                    writer5.close()
                    output5.seek(0)
                    st.download_button(label='导出行政组别统计表', data=output5,
                                      file_name='行政组别统计表.xlsx',
                                      mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')

                st.markdown('</div>', unsafe_allow_html=True)

            with tab3:
                st.markdown('<div class="tab-content">', unsafe_allow_html=True)
                
                st.subheader('一次性解决率统计')
                
                if '话务接听量(总)' in filtered_df.columns:
                    if '日期' in filtered_df.columns:
                        if pd.api.types.is_datetime64_any_dtype(filtered_df['日期']):
                            min_date = filtered_df['日期'].min().date()
                            max_date = filtered_df['日期'].max().date()
                        else:
                            filtered_df['日期'] = pd.to_datetime(filtered_df['日期'], errors='coerce')
                            min_date = filtered_df['日期'].min().date() if not filtered_df['日期'].isna().all() else pd.Timestamp.now().date()
                            max_date = filtered_df['日期'].max().date() if not filtered_df['日期'].isna().all() else pd.Timestamp.now().date()
                        
                        col_start, col_end = st.columns(2)
                        with col_start:
                            start_date = st.date_input('开始日期', min_date, min_value=min_date, max_value=max_date)
                        with col_end:
                            end_date = st.date_input('结束日期', max_date, min_value=min_date, max_value=max_date)
                        
                        date_filtered = filtered_df[(filtered_df['日期'] >= pd.Timestamp(start_date)) & 
                                                   (filtered_df['日期'] <= pd.Timestamp(end_date))]
                    else:
                        date_filtered = filtered_df.copy()
                    
                    st.markdown('---')
                    st.subheader('📊 整体分析')
                    
                    col1, col2 = st.columns(2)
                    with col1:
                        overall_city_filter = st.selectbox('城市', ['整体（成都+合肥）', '成都', '合肥'], key='overall_city', index=0)
                    with col2:
                        overall_attr_filter = st.selectbox('员工属性', ['全部', '自营', '京北方', '河北博岳'], key='overall_attr')
                    
                    overall_filtered = date_filtered.copy()
                    if overall_city_filter != '整体（成都+合肥）':
                        overall_filtered = overall_filtered[overall_filtered['行政组别'].astype(str).str.startswith(overall_city_filter)]
                    if overall_attr_filter != '全部':
                        overall_filtered = overall_filtered[overall_filtered['员工属性'] == overall_attr_filter]
                    
                    result_data = []
                    
                    if overall_city_filter == '整体（成都+合肥）':
                        for city in ['成都', '合肥']:
                            temp_city_df = overall_filtered[overall_filtered['行政组别'].astype(str).str.startswith(city)]
                            city_total = len(temp_city_df)
                            city_total_call = temp_city_df['话务接听量(总)'].sum()
                            city_total_ticket = temp_city_df['工单生成数'].sum()
                            city_avg = (1 - city_total_ticket / city_total_call) * 100 if city_total_call > 0 else None
                            
                            result_data.append({
                                '层级': city,
                                '有效人数': city_total,
                                '平均一次性解决率(%)': f"{city_avg:.2f}%" if pd.notna(city_avg) else ''
                            })
                            
                            for attr in ['自营', '京北方', '河北博岳']:
                                attr_df = temp_city_df[temp_city_df['员工属性'] == attr]
                                attr_count = len(attr_df)
                                attr_call = attr_df['话务接听量(总)'].sum()
                                attr_ticket = attr_df['工单生成数'].sum()
                                attr_avg = (1 - attr_ticket / attr_call) * 100 if attr_call > 0 else None
                                
                                result_data.append({
                                    '层级': f'　├─ {attr}',
                                    '有效人数': attr_count,
                                    '平均一次性解决率(%)': f"{attr_avg:.2f}%" if pd.notna(attr_avg) else ''
                                })
                    else:
                        city_total = len(overall_filtered)
                        city_total_call = overall_filtered['话务接听量(总)'].sum()
                        city_total_ticket = overall_filtered['工单生成数'].sum()
                        city_avg = (1 - city_total_ticket / city_total_call) * 100 if city_total_call > 0 else None
                        
                        result_data.append({
                            '层级': overall_city_filter,
                            '有效人数': city_total,
                            '平均一次性解决率(%)': f"{city_avg:.2f}%" if pd.notna(city_avg) else ''
                        })
                        
                        for attr in ['自营', '京北方', '河北博岳']:
                            attr_df = overall_filtered[overall_filtered['员工属性'] == attr]
                            attr_count = len(attr_df)
                            attr_call = attr_df['话务接听量(总)'].sum()
                            attr_ticket = attr_df['工单生成数'].sum()
                            attr_avg = (1 - attr_ticket / attr_call) * 100 if attr_call > 0 else None
                            
                            result_data.append({
                                '层级': f'　├─ {attr}',
                                '有效人数': attr_count,
                                '平均一次性解决率(%)': f"{attr_avg:.2f}%" if pd.notna(attr_avg) else ''
                            })
                    
                    overall_df = pd.DataFrame(result_data)
                    
                    def highlight_city(row):
                        if not row['层级'].startswith('　'):
                            return ['background-color: #f0f9ff; font-weight: 600'] * len(row)
                        return [''] * len(row)
                    
                    st.dataframe(overall_df.style.apply(highlight_city, axis=1), use_container_width=True)
                    
                    st.markdown('---')
                    st.subheader('🏙️ 成都 VS 合肥')
                    
                    col1 = st.columns(1)[0]
                    with col1:
                        city_attr_filter = st.selectbox('员工属性', ['全部', '自营', '京北方', '河北博岳'], key='city_attr')
                    
                    city_filtered = date_filtered.copy()
                    if city_attr_filter != '全部':
                        city_filtered = city_filtered[city_filtered['员工属性'] == city_attr_filter]
                    
                    city_data = []
                    for city in ['成都', '合肥']:
                        city_df = city_filtered[city_filtered['行政组别'].astype(str).str.startswith(city)]
                        city_count = len(city_df)
                        city_total_call = city_df['话务接听量(总)'].sum()
                        city_total_ticket = city_df['工单生成数'].sum()
                        city_avg = (1 - city_total_ticket / city_total_call) * 100 if city_total_call > 0 else None
                        
                        city_self = city_df[city_df['员工属性'] == '自营']
                        self_call = city_self['话务接听量(总)'].sum()
                        self_ticket = city_self['工单生成数'].sum()
                        self_avg = (1 - self_ticket / self_call) * 100 if self_call > 0 else None
                        
                        city_jb = city_df[city_df['员工属性'] == '京北方']
                        jb_call = city_jb['话务接听量(总)'].sum()
                        jb_ticket = city_jb['工单生成数'].sum()
                        jb_avg = (1 - jb_ticket / jb_call) * 100 if jb_call > 0 else None
                        
                        city_by = city_df[city_df['员工属性'] == '河北博岳']
                        by_call = city_by['话务接听量(总)'].sum()
                        by_ticket = city_by['工单生成数'].sum()
                        by_avg = (1 - by_ticket / by_call) * 100 if by_call > 0 else None
                        
                        city_data.append({
                            '城市': city,
                            '有效人数': city_count,
                            '平均一次性解决率(%)': f"{city_avg:.2f}%" if pd.notna(city_avg) else '',
                            '自营平均解决率': f"{self_avg:.2f}%" if pd.notna(self_avg) else '',
                            '京北方平均解决率': f"{jb_avg:.2f}%" if pd.notna(jb_avg) else '',
                            '博岳平均解决率': f"{by_avg:.2f}%" if pd.notna(by_avg) else ''
                        })
                    
                    city_df = pd.DataFrame(city_data)
                    
                    if len(city_df) == 2:
                        chengdu_rate = float(city_df.iloc[0]['平均一次性解决率(%)'].replace('%', '')) if city_df.iloc[0]['平均一次性解决率(%)'] else None
                        hefei_rate = float(city_df.iloc[1]['平均一次性解决率(%)'].replace('%', '')) if city_df.iloc[1]['平均一次性解决率(%)'] else None
                        
                        if chengdu_rate is not None and hefei_rate is not None:
                            if chengdu_rate > hefei_rate:
                                city_df.iloc[0, city_df.columns.get_loc('平均一次性解决率(%)')] = f"{city_df.iloc[0]['平均一次性解决率(%)']} ↑"
                                city_df.iloc[1, city_df.columns.get_loc('平均一次性解决率(%)')] = f"{city_df.iloc[1]['平均一次性解决率(%)']} ↓"
                            elif chengdu_rate < hefei_rate:
                                city_df.iloc[0, city_df.columns.get_loc('平均一次性解决率(%)')] = f"{city_df.iloc[0]['平均一次性解决率(%)']} ↓"
                                city_df.iloc[1, city_df.columns.get_loc('平均一次性解决率(%)')] = f"{city_df.iloc[1]['平均一次性解决率(%)']} ↑"
                    
                    def highlight_city(row):
                        styles = []
                        for col in city_df.columns:
                            if col == '平均一次性解决率(%)':
                                if '↑' in str(row[col]):
                                    styles.append('color: #22c55e; font-weight: 600')
                                elif '↓' in str(row[col]):
                                    styles.append('color: #ef4444; font-weight: 600')
                                else:
                                    styles.append('')
                            else:
                                styles.append('')
                        return styles
                    
                    st.dataframe(city_df.style.apply(highlight_city, axis=1), use_container_width=True)
                    
                    st.markdown('---')
                    st.subheader('📈 员工属性一次性解决率汇总')
                    
                    col1, col2 = st.columns(2)
                    with col1:
                        summary_city_filter = st.selectbox('城市', ['整体（成都+合肥）', '成都', '合肥'], key='summary_city', index=0)
                    with col2:
                        summary_attr_filter = st.selectbox('员工属性', ['全部', '自营', '京北方', '河北博岳'], key='summary_attr')
                    
                    summary_filtered = date_filtered.copy()
                    if summary_city_filter != '整体（成都+合肥）':
                        summary_filtered = summary_filtered[summary_filtered['行政组别'].astype(str).str.startswith(summary_city_filter)]
                    if summary_attr_filter != '全部':
                        summary_filtered = summary_filtered[summary_filtered['员工属性'] == summary_attr_filter]
                    
                    result_data = []
                    
                    if summary_city_filter == '整体（成都+合肥）':
                        for city in ['成都', '合肥']:
                            city_df = summary_filtered[summary_filtered['行政组别'].astype(str).str.startswith(city)]
                            city_total = len(city_df)
                            city_call = city_df['话务接听量(总)'].sum()
                            city_ticket = city_df['工单生成数'].sum()
                            city_avg = (1 - city_ticket / city_call) * 100 if city_call > 0 else None
                            
                            result_data.append({
                                '城市': city,
                                '层级': city,
                                '有效人数': city_total,
                                '平均一次性解决率(%)': f"{city_avg:.2f}%" if pd.notna(city_avg) else ''
                            })
                            
                            for attr in ['自营', '京北方', '河北博岳']:
                                attr_df = city_df[city_df['员工属性'] == attr]
                                attr_count = len(attr_df)
                                attr_call = attr_df['话务接听量(总)'].sum()
                                attr_ticket = attr_df['工单生成数'].sum()
                                attr_avg = (1 - attr_ticket / attr_call) * 100 if attr_call > 0 else None
                                
                                result_data.append({
                                    '城市': city,
                                    '层级': f'　├─ {attr}',
                                    '有效人数': attr_count,
                                    '平均一次性解决率(%)': f"{attr_avg:.2f}%" if pd.notna(attr_avg) else ''
                                })
                    else:
                        city_df = summary_filtered
                        city_total = len(city_df)
                        city_call = city_df['话务接听量(总)'].sum()
                        city_ticket = city_df['工单生成数'].sum()
                        city_avg = (1 - city_ticket / city_call) * 100 if city_call > 0 else None
                        
                        result_data.append({
                            '城市': summary_city_filter,
                            '层级': summary_city_filter,
                            '有效人数': city_total,
                            '平均一次性解决率(%)': f"{city_avg:.2f}%" if pd.notna(city_avg) else ''
                        })
                        
                        for attr in ['自营', '京北方', '河北博岳']:
                            attr_df = city_df[city_df['员工属性'] == attr]
                            attr_count = len(attr_df)
                            attr_call = attr_df['话务接听量(总)'].sum()
                            attr_ticket = attr_df['工单生成数'].sum()
                            attr_avg = (1 - attr_ticket / attr_call) * 100 if attr_call > 0 else None
                            
                            result_data.append({
                                '城市': summary_city_filter,
                                '层级': f'　├─ {attr}',
                                '有效人数': attr_count,
                                '平均一次性解决率(%)': f"{attr_avg:.2f}%" if pd.notna(attr_avg) else ''
                            })
                    
                    attr_summary = pd.DataFrame(result_data)
                    
                    if summary_city_filter == '整体（成都+合肥）':
                        for attr in ['成都', '自营', '京北方', '河北博岳']:
                            chengdu_row = attr_summary[(attr_summary['城市'] == '成都') & 
                                                       (attr_summary['层级'].str.contains(attr))]
                            hefei_row = attr_summary[(attr_summary['城市'] == '合肥') & 
                                                     (attr_summary['层级'].str.contains(attr))]
                            
                            if len(chengdu_row) > 0 and len(hefei_row) > 0:
                                chengdu_rate = float(chengdu_row.iloc[0]['平均一次性解决率(%)'].replace('%', '')) if chengdu_row.iloc[0]['平均一次性解决率(%)'] else None
                                hefei_rate = float(hefei_row.iloc[0]['平均一次性解决率(%)'].replace('%', '')) if hefei_row.iloc[0]['平均一次性解决率(%)'] else None
                                
                                if chengdu_rate is not None and hefei_rate is not None:
                                    chengdu_idx = chengdu_row.index[0]
                                    hefei_idx = hefei_row.index[0]
                                    
                                    if chengdu_rate > hefei_rate:
                                        attr_summary.at[chengdu_idx, '平均一次性解决率(%)'] = f"{attr_summary.at[chengdu_idx, '平均一次性解决率(%)']} ↑"
                                        attr_summary.at[hefei_idx, '平均一次性解决率(%)'] = f"{attr_summary.at[hefei_idx, '平均一次性解决率(%)']} ↓"
                                    elif chengdu_rate < hefei_rate:
                                        attr_summary.at[chengdu_idx, '平均一次性解决率(%)'] = f"{attr_summary.at[chengdu_idx, '平均一次性解决率(%)']} ↓"
                                        attr_summary.at[hefei_idx, '平均一次性解决率(%)'] = f"{attr_summary.at[hefei_idx, '平均一次性解决率(%)']} ↑"
                    
                    def highlight_attr_summary(row):
                        styles = []
                        for col in attr_summary.columns:
                            if col == '层级':
                                if not row['层级'].startswith('　'):
                                    styles.append('background-color: #f0f9ff; font-weight: 600')
                                else:
                                    styles.append('')
                            elif col == '平均一次性解决率(%)':
                                if '↑' in str(row[col]):
                                    styles.append('color: #22c55e; font-weight: 600')
                                elif '↓' in str(row[col]):
                                    styles.append('color: #ef4444; font-weight: 600')
                                else:
                                    styles.append('')
                            else:
                                styles.append('')
                        return styles
                    
                    st.dataframe(attr_summary.style.apply(highlight_attr_summary, axis=1), use_container_width=True)
                    
                    st.markdown('---')
                    st.subheader('📊 一次性解决率区间分布')
                    
                    col1, col2 = st.columns(2)
                    with col1:
                        interval_city_filter = st.selectbox('城市', ['整体（成都+合肥）', '成都', '合肥'], key='interval_city', index=0)
                    with col2:
                        interval_attr_filter = st.selectbox('员工属性', ['全部', '自营', '京北方', '河北博岳'], key='interval_attr')
                    
                    interval_filtered = date_filtered.copy()
                    if interval_city_filter != '整体（成都+合肥）':
                        interval_filtered = interval_filtered[interval_filtered['行政组别'].astype(str).str.startswith(interval_city_filter)]
                    if interval_attr_filter != '全部':
                        interval_filtered = interval_filtered[interval_filtered['员工属性'] == interval_attr_filter]
                    
                    def get_interval(value):
                        if pd.isna(value):
                            return '未知'
                        if value >= 90:
                            return '90%~100%'
                        elif value >= 80:
                            return '80%~89.99%'
                        elif value >= 70:
                            return '70%~79.99%'
                        else:
                            return '＜70%'
                    
                    if interval_city_filter == '整体（成都+合肥）':
                        result_data = []
                        for city in ['成都', '合肥']:
                            city_df = interval_filtered[interval_filtered['行政组别'].astype(str).str.startswith(city)].copy()
                            city_df['解决率数值'] = city_df.apply(
                                lambda row: (1 - row['工单生成数'] / row['话务接听量(总)']) * 100 
                                if pd.notna(row['工单生成数']) and pd.notna(row['话务接听量(总)']) and row['话务接听量(总)'] > 0 
                                else None, axis=1
                            )
                            city_df['解决率区间'] = city_df['解决率数值'].apply(get_interval)
                            
                            count_col = '员工姓名' if '员工姓名' in city_df.columns else city_df.columns[0]
                            city_pivot = city_df.groupby(['解决率区间', '员工属性'])[count_col].count().unstack(fill_value=0).reset_index()
                            
                            for attr in ['自营', '京北方', '河北博岳']:
                                if attr not in city_pivot.columns:
                                    city_pivot[attr] = 0
                            
                            city_pivot['城市'] = city
                            result_data.append(city_pivot)
                        
                        interval_pivot = pd.concat(result_data, ignore_index=True)
                        
                        interval_pivot['整体人数'] = interval_pivot[['自营', '京北方', '河北博岳']].sum(axis=1)
                        
                        interval_pivot = interval_pivot.rename(columns={
                            '自营': '自营人数',
                            '京北方': '京北方人数',
                            '河北博岳': '博岳人数'
                        })
                        
                        interval_order = ['90%~100%', '80%~89.99%', '70%~79.99%', '＜70%', '未知']
                        interval_pivot['解决率区间'] = pd.Categorical(interval_pivot['解决率区间'], categories=interval_order, ordered=True)
                        interval_pivot = interval_pivot.sort_values(['城市', '解决率区间'])
                    else:
                        interval_filtered['解决率数值'] = interval_filtered.apply(
                            lambda row: (1 - row['工单生成数'] / row['话务接听量(总)']) * 100 
                            if pd.notna(row['工单生成数']) and pd.notna(row['话务接听量(总)']) and row['话务接听量(总)'] > 0 
                            else None, axis=1
                        )
                        
                        interval_filtered['解决率区间'] = interval_filtered['解决率数值'].apply(get_interval)
                        
                        count_col = '员工姓名' if '员工姓名' in interval_filtered.columns else interval_filtered.columns[0]
                        interval_pivot = interval_filtered.groupby(['解决率区间', '员工属性'])[count_col].count().unstack(fill_value=0).reset_index()
                        
                        for attr in ['自营', '京北方', '河北博岳']:
                            if attr not in interval_pivot.columns:
                                interval_pivot[attr] = 0
                        
                        interval_pivot['整体人数'] = interval_pivot[['自营', '京北方', '河北博岳']].sum(axis=1)
                        interval_pivot['城市'] = interval_city_filter
                        
                        interval_pivot = interval_pivot.rename(columns={
                            '自营': '自营人数',
                            '京北方': '京北方人数',
                            '河北博岳': '博岳人数'
                        })
                        
                        interval_order = ['90%~100%', '80%~89.99%', '70%~79.99%', '＜70%', '未知']
                        interval_pivot['解决率区间'] = pd.Categorical(interval_pivot['解决率区间'], categories=interval_order, ordered=True)
                        interval_pivot = interval_pivot.sort_values(['城市', '解决率区间'])
                    
                    interval_pivot = interval_pivot[['城市', '解决率区间', '整体人数', '自营人数', '京北方人数', '博岳人数']]
                    
                    st.dataframe(interval_pivot, use_container_width=True)
                    
                    output6 = io.BytesIO()
                    writer6 = pd.ExcelWriter(output6, engine='openpyxl')
                    overall_df.to_excel(writer6, index=False, sheet_name='整体分析')
                    city_df.to_excel(writer6, index=False, sheet_name='城市对比')
                    attr_summary.to_excel(writer6, index=False, sheet_name='属性汇总')
                    interval_pivot.to_excel(writer6, index=False, sheet_name='区间分布')
                    writer6.close()
                    output6.seek(0)
                    st.download_button(label='导出一次性解决率数据', data=output6,
                                      file_name='一次性解决率统计.xlsx',
                                      mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
                else:
                    st.warning("缺少必要的列：话务接听量(总)")
                
                st.markdown('</div>', unsafe_allow_html=True)

    else:
        reset_filters()
        st.markdown("""
        <div style="text-align: center; padding: 5rem;">
            <h2>请上传一次性解决率数据 Excel 文件开始分析</h2>
            <p style="color: #6b7280;">支持 .xlsx 和 .xls 格式</p>
        </div>
        """, unsafe_allow_html=True)

else:
    st.markdown('<div class="tab-content">', unsafe_allow_html=True)
    
    st.markdown("""
        <div style="
            text-align: center;
            margin-bottom: 2rem;
            padding-bottom: 1rem;
            border-bottom: 2px solid #e5e7eb;
        ">
            <h1 style="
                font-size: 1.75rem;
                font-weight: 700;
                color: #1f2937;
                margin: 0 0 0.5rem 0;
            ">
                协商还款工单占比分析
            </h1>
        </div>
    """, unsafe_allow_html=True)

    work_order_file = st.file_uploader("上传工单 Excel 文件", type=["xlsx", "xls"], key='workorder_uploader')

    if work_order_file:
        df = pd.read_excel(work_order_file, header=0)
        df = df.dropna(axis=1, how='all')
        df = df.dropna(axis=0, how='all')
        df.columns = [col.strip().replace('\n', '').replace('\r', '') if isinstance(col, str) else col for col in df.columns]
        st.session_state['workorder_data'] = df
        st.session_state['workorder_columns'] = df.columns.tolist()
    elif 'workorder_data' in st.session_state:
        df = st.session_state['workorder_data']

    if 'df' in locals() and '一级工单类型' in df.columns and '投诉业务类别明细' in df.columns:
        work_order_df = df.copy()
            
        work_order_df['一级工单类型'] = work_order_df['一级工单类型'].astype(str).fillna('')
        work_order_df['投诉业务类别明细'] = work_order_df['投诉业务类别明细'].astype(str).fillna('')
        
        work_order_df = work_order_df[
            (work_order_df['一级工单类型'] != '') & 
            (work_order_df['一级工单类型'] != 'nan') &
            (~work_order_df['一级工单类型'].str.contains('测试', case=False))
        ]
        
        work_order_df['非投诉工单'] = work_order_df['一级工单类型'] != '投诉'
        work_order_df['投诉工单'] = work_order_df['一级工单类型'] == '投诉'
        
        work_order_df['协商还款工单'] = (
            (work_order_df['非投诉工单'] & work_order_df['一级工单类型'].str.contains('协商还款')) |
            (work_order_df['投诉工单'] & work_order_df['投诉业务类别明细'].str.contains('协商还款'))
        )
        
        work_order_df['投诉-协商还款'] = (
            work_order_df['投诉工单'] & work_order_df['投诉业务类别明细'].str.contains('协商还款')
        )
        
        work_order_df['非投诉-协商还款'] = (
            work_order_df['非投诉工单'] & work_order_df['一级工单类型'].str.contains('协商还款')
        )

        work_order_df['城市'] = work_order_df['座席员'].apply(
            lambda x: str(x).split('-')[0] if pd.notna(x) and '-' in str(x) else '未知'
        )

        col_filter1, col_filter2, col_filter3 = st.columns(3)
        with col_filter1:
            city_filter_options = ['全部', '成都', '合肥']
            selected_city = st.selectbox('城市', city_filter_options, key='city_filter')
        
        with col_filter2:
            if selected_city == '全部':
                filtered_by_city = work_order_df
            else:
                filtered_by_city = work_order_df[work_order_df['城市'] == selected_city]
            
            agent_options = ['全部'] + sorted(filtered_by_city['座席员'].dropna().unique().tolist()) if '座席员' in filtered_by_city.columns else ['全部']
            selected_agents = st.multiselect('座席员', agent_options, default=['全部'], key='agent_multiselect')
        
        with col_filter3:
            if '日期' in work_order_df.columns:
                work_order_df['日期'] = pd.to_datetime(work_order_df['日期'], errors='coerce')
                min_date = work_order_df['日期'].min().date() if not work_order_df['日期'].isna().all() else pd.Timestamp.now().date()
                max_date = work_order_df['日期'].max().date() if not work_order_df['日期'].isna().all() else pd.Timestamp.now().date()
                
                date_range = st.date_input('日期范围', [min_date, max_date], min_value=min_date, max_value=max_date, key='date_range')
                start_date, end_date = date_range
            else:
                st.write('无日期字段')
                start_date = None
                end_date = None

        filtered_work_order = work_order_df.copy()
        
        if selected_city != '全部':
            filtered_work_order = filtered_work_order[filtered_work_order['城市'] == selected_city]
        
        if '座席员' in filtered_work_order.columns and '全部' not in selected_agents and selected_agents:
            filtered_work_order = filtered_work_order[filtered_work_order['座席员'].isin(selected_agents)]
        
        if start_date and end_date:
            filtered_work_order = filtered_work_order[
                (filtered_work_order['日期'] >= pd.Timestamp(start_date)) & 
                (filtered_work_order['日期'] <= pd.Timestamp(end_date))
            ]

        st.markdown('---')
        st.subheader('📊 维度1：非投诉工单维度（协商还款占比）')
        col1, col2 = st.columns(2)
        
        with col1:
            non_complaint_total = filtered_work_order['非投诉工单'].sum()
            non_complaint_negotiation = filtered_work_order['非投诉-协商还款'].sum()
            non_complaint_ratio = (non_complaint_negotiation / non_complaint_total * 100) if non_complaint_total > 0 else 0
            
            dim1_table = pd.DataFrame([{
                '指标': '非投诉工单总数',
                '数值': non_complaint_total
            }, {
                '指标': '协商还款工单数量',
                '数值': non_complaint_negotiation
            }, {
                '指标': '占比',
                '数值': f"{non_complaint_ratio:.2f}%"
            }])
            st.dataframe(dim1_table, use_container_width=True)
        
        with col2:
            labels = ['协商还款工单', '其他非投诉工单']
            values = [non_complaint_negotiation, non_complaint_total - non_complaint_negotiation]
            
            fig1 = go.Figure(data=[go.Pie(
                labels=labels,
                values=values,
                hole=0.4,
                marker=dict(colors=['#3b82f6', '#e5e7eb']),
                textinfo='label+percent',
                textfont=dict(size=12)
            )])
            fig1.update_layout(
                title='非投诉工单协商还款占比',
                title_font=dict(size=14),
                showlegend=True,
                height=300
            )
            st.plotly_chart(fig1, use_container_width=True)

        st.markdown('---')
        st.subheader('📊 维度2：投诉工单维度（协商还款占比）')
        col1, col2 = st.columns(2)
        
        with col1:
            complaint_total = filtered_work_order['投诉工单'].sum()
            complaint_negotiation = filtered_work_order['投诉-协商还款'].sum()
            complaint_ratio = (complaint_negotiation / complaint_total * 100) if complaint_total > 0 else 0
            
            dim2_table = pd.DataFrame([{
                '指标': '投诉工单总数',
                '数值': complaint_total
            }, {
                '指标': '投诉-协商还款工单数量',
                '数值': complaint_negotiation
            }, {
                '指标': '占比',
                '数值': f"{complaint_ratio:.2f}%"
            }])
            st.dataframe(dim2_table, use_container_width=True)
        
        with col2:
            labels = ['投诉-协商还款工单', '其他投诉工单']
            values = [complaint_negotiation, complaint_total - complaint_negotiation]
            
            fig2 = go.Figure(data=[go.Pie(
                labels=labels,
                values=values,
                hole=0.4,
                marker=dict(colors=['#ef4444', '#fecaca']),
                textinfo='label+percent',
                textfont=dict(size=12),
                pull=[0.05, 0],
                hoverinfo='label+value+percent'
            )])
            fig2.update_layout(
                title='投诉工单协商还款占比',
                title_font=dict(size=14),
                showlegend=True,
                height=300
            )
            st.plotly_chart(fig2, use_container_width=True)

        st.markdown('---')
        st.subheader('📊 维度3：座席员维度（分人占比对比）')
        col1, col2 = st.columns(2)
        
        with col1:
            if '座席员' in filtered_work_order.columns:
                agent_stats = filtered_work_order.groupby('座席员').agg(
                    non_complaint_total=('非投诉工单', 'sum'),
                    non_complaint_negotiation=('非投诉-协商还款', 'sum'),
                    complaint_total=('投诉工单', 'sum'),
                    complaint_negotiation=('投诉-协商还款', 'sum')
                ).reset_index()
                
                agent_stats['非投诉占比'] = agent_stats.apply(
                    lambda row: f"{(row['non_complaint_negotiation'] / row['non_complaint_total'] * 100):.2f}%" 
                    if row['non_complaint_total'] > 0 else '-', axis=1
                )
                agent_stats['投诉占比'] = agent_stats.apply(
                    lambda row: f"{(row['complaint_negotiation'] / row['complaint_total'] * 100):.2f}%" 
                    if row['complaint_total'] > 0 else '-', axis=1
                )
                
                agent_stats['非投诉占比数值'] = agent_stats['非投诉占比'].apply(
                    lambda x: float(x.replace('%', '')) if x != '-' else 0
                )
                agent_stats['投诉占比数值'] = agent_stats['投诉占比'].apply(
                    lambda x: float(x.replace('%', '')) if x != '-' else 0
                )
                
                agent_stats['高占比标记'] = agent_stats.apply(
                    lambda row: '⚠️' if (row['非投诉占比数值'] >= 50 or row['投诉占比数值'] >= 50) else '',
                    axis=1
                )
                
                agent_stats = agent_stats.rename(columns={
                    '座席员': '座席姓名',
                    'non_complaint_total': '非投诉工单总量',
                    'non_complaint_negotiation': '非投诉-协商量',
                    'complaint_total': '投诉工单总量',
                    'complaint_negotiation': '投诉-协商量'
                })
                
                agent_stats = agent_stats[['座席姓名', '高占比标记', '非投诉工单总量', '非投诉-协商量', '非投诉占比', '投诉工单总量', '投诉-协商量', '投诉占比']]
                
                def highlight_high_ratio(row):
                    styles = []
                    for col in agent_stats.columns:
                        if col == '高占比标记':
                            styles.append('font-weight: bold; color: #ef4444')
                        elif col == '非投诉占比':
                            if row[col] != '-':
                                val = float(row[col].replace('%', ''))
                                if val >= 50:
                                    styles.append('background-color: #fee2e2; color: #dc2626; font-weight: 600')
                                else:
                                    styles.append('')
                            else:
                                styles.append('')
                        elif col == '投诉占比':
                            if row[col] != '-':
                                val = float(row[col].replace('%', ''))
                                if val >= 50:
                                    styles.append('background-color: #fee2e2; color: #dc2626; font-weight: 600')
                                else:
                                    styles.append('')
                            else:
                                styles.append('')
                        else:
                            styles.append('')
                    return styles
                
                st.dataframe(agent_stats.style.apply(highlight_high_ratio, axis=1), use_container_width=True)
            else:
                st.warning('缺少座席员字段')
        
        with col2:
            if '座席员' in filtered_work_order.columns:
                agent_stats_for_chart = agent_stats.copy()
                
                agent_stats_for_chart['非投诉占比数值'] = agent_stats_for_chart['非投诉占比'].apply(
                    lambda x: float(x.replace('%', '')) if x != '-' else 0
                )
                agent_stats_for_chart['投诉占比数值'] = agent_stats_for_chart['投诉占比'].apply(
                    lambda x: float(x.replace('%', '')) if x != '-' else 0
                )
                
                high_ratio_mask = agent_stats_for_chart['高占比标记'] == '⚠️'
                
                fig3 = go.Figure()
                fig3.add_trace(go.Scatter(
                    x=agent_stats_for_chart['座席姓名'],
                    y=agent_stats_for_chart['非投诉占比数值'],
                    name='非投诉协商占比',
                    mode='lines+markers',
                    line=dict(color='#3b82f6', width=2),
                    marker=dict(
                        color=['#ef4444' if mask else '#3b82f6' for mask in high_ratio_mask],
                        size=[10 if mask else 6 for mask in high_ratio_mask],
                        symbol=['star' if mask else 'circle' for mask in high_ratio_mask]
                    ),
                    yaxis='y1'
                ))
                fig3.add_trace(go.Scatter(
                    x=agent_stats_for_chart['座席姓名'],
                    y=agent_stats_for_chart['投诉占比数值'],
                    name='投诉协商占比',
                    mode='lines+markers',
                    line=dict(color='#ef4444', width=2),
                    marker=dict(
                        color=['#ef4444' if mask else '#ef4444' for mask in high_ratio_mask],
                        size=[10 if mask else 6 for mask in high_ratio_mask],
                        symbol=['star' if mask else 'circle' for mask in high_ratio_mask]
                    ),
                    yaxis='y2'
                ))
                fig3.update_layout(
                    title='座席员协商还款占比对比',
                    title_font=dict(size=14),
                    xaxis_title='座席员',
                    yaxis=dict(
                        title='非投诉协商占比(%)',
                        side='left',
                        range=[0, 100]
                    ),
                    yaxis2=dict(
                        title='投诉协商占比(%)',
                        side='right',
                        range=[0, 100],
                        overlaying='y'
                    ),
                    height=300,
                    legend=dict(orientation='h', yanchor='bottom', y=1.02, xanchor='right', x=1)
                )
                st.plotly_chart(fig3, use_container_width=True)
        
        st.subheader('📊 业务类型分析')
        col_filter = st.columns(1)
        with col_filter[0]:
            business_type_options = [
                '非投诉工单：一级类型占比',
                '投诉工单：业务类别占比',
                '投诉工单：客服渠道登记占比'
            ]
            selected_business_type = st.selectbox('业务类型分析维度', business_type_options, 
                                                 index=0, key='business_type_select')
        
        col1, col2 = st.columns(2)
        
        if selected_business_type == '非投诉工单：一级类型占比':
            non_complaint_df = filtered_work_order[filtered_work_order['非投诉工单']]
            type_stats = non_complaint_df.groupby('一级工单类型').size().reset_index(name='数量')
            type_stats['占非投诉总数比例'] = type_stats['数量'] / type_stats['数量'].sum() * 100
            type_stats['占比数值'] = type_stats['占非投诉总数比例']
            type_stats['占非投诉总数比例'] = type_stats['占非投诉总数比例'].apply(lambda x: f"{x:.2f}%")
            
            type_stats = type_stats.sort_values('占比数值', ascending=False)
            type_stats['高亮'] = False
            type_stats.loc[type_stats.index[:3], '高亮'] = True
            type_stats['重点关注'] = type_stats['高亮'].apply(lambda x: '是' if x else '否')
            
            type_stats = type_stats.sort_values('数量', ascending=False)
            
            top_n = 10
            if len(type_stats) > top_n:
                top_categories = type_stats.head(top_n).copy()
                other_count = type_stats.iloc[top_n:]['数量'].sum()
                other_percent = type_stats.iloc[top_n:]['占比数值'].sum()
                other_row = pd.DataFrame({
                    '一级工单类型': ['其他'],
                    '数量': [other_count],
                    '占非投诉总数比例': [f"{other_percent:.2f}%"],
                    '占比数值': [other_percent],
                    '高亮': [False],
                    '重点关注': ['否']
                })
                type_stats = pd.concat([top_categories, other_row], ignore_index=True)
            
            type_stats = type_stats.sort_values('数量', ascending=True)
            
            with col1:
                st.dataframe(type_stats[['一级工单类型', '数量', '占非投诉总数比例', '重点关注']], use_container_width=True)
            
            with col2:
                colors = ['#f97316' if highlight else '#94a3b8' for highlight in type_stats['高亮']]
                fig_business = go.Figure(data=[go.Bar(
                    y=type_stats['一级工单类型'],
                    x=type_stats['数量'],
                    orientation='h',
                    marker=dict(color=colors),
                    text=[f"{num} ({pct})" for num, pct in zip(type_stats['数量'], type_stats['占非投诉总数比例'])],
                    textposition='auto',
                    textfont=dict(size=10)
                )])
                fig_business.update_layout(
                    title='📊 非投诉工单一级类型占比（Top 10+其他）',
                    height=400,
                    xaxis_title='工单数量',
                    yaxis_title='一级工单类型',
                    margin=dict(l=120, r=20, t=50, b=20),
                    legend=dict(orientation='v', yanchor='middle', y=0.5, xanchor='right', x=1.1)
                )
                st.plotly_chart(fig_business, use_container_width=True)
        
        elif selected_business_type == '投诉工单：业务类别占比':
            complaint_df = filtered_work_order[filtered_work_order['投诉工单']]
            category_stats = complaint_df.groupby('投诉业务类别明细').size().reset_index(name='数量')
            category_stats['占投诉总数比例'] = category_stats['数量'] / category_stats['数量'].sum() * 100
            category_stats['占比数值'] = category_stats['占投诉总数比例']
            category_stats['占投诉总数比例'] = category_stats['占投诉总数比例'].apply(lambda x: f"{x:.2f}%")
            
            category_stats['高亮'] = False
            category_stats.loc[category_stats.index[:3], '高亮'] = True
            category_stats['重点关注'] = category_stats['高亮'].apply(lambda x: '是' if x else '否')
            
            category_stats = category_stats.sort_values('数量', ascending=False)
            
            top_n = 10
            if len(category_stats) > top_n:
                top_categories = category_stats.head(top_n).copy()
                other_count = category_stats.iloc[top_n:]['数量'].sum()
                other_percent = category_stats.iloc[top_n:]['占比数值'].sum()
                other_row = pd.DataFrame({
                    '投诉业务类别明细': ['其他'],
                    '数量': [other_count],
                    '占投诉总数比例': [f"{other_percent:.2f}%"],
                    '占比数值': [other_percent],
                    '高亮': [False],
                    '重点关注': ['否']
                })
                category_stats = pd.concat([top_categories, other_row], ignore_index=True)
            
            category_stats = category_stats.sort_values('数量', ascending=True)
            
            with col1:
                st.dataframe(category_stats[['投诉业务类别明细', '数量', '占投诉总数比例', '重点关注']], use_container_width=True)
            
            with col2:
                colors = ['#f97316' if highlight else '#94a3b8' for highlight in category_stats['高亮']]
                fig_business = go.Figure(data=[go.Bar(
                    y=category_stats['投诉业务类别明细'],
                    x=category_stats['数量'],
                    orientation='h',
                    marker=dict(color=colors),
                    text=[f"{num} ({pct})" for num, pct in zip(category_stats['数量'], category_stats['占投诉总数比例'])],
                    textposition='auto',
                    textfont=dict(size=10)
                )])
                fig_business.update_layout(
                    title='📊 投诉工单业务类别占比（Top 10+其他）',
                    height=400,
                    xaxis_title='工单数量',
                    yaxis_title='投诉业务类别',
                    margin=dict(l=120, r=20, t=50, b=20)
                )
                st.plotly_chart(fig_business, use_container_width=True)
        
        elif selected_business_type == '投诉工单：客服渠道登记占比':
            complaint_df = filtered_work_order[filtered_work_order['投诉工单']]
            channel_stats = complaint_df.groupby('投诉业务类别明细').size().reset_index(name='数量')
            channel_stats['占客服渠道登记投诉比例'] = channel_stats['数量'] / channel_stats['数量'].sum() * 100
            channel_stats['占比数值'] = channel_stats['占客服渠道登记投诉比例']
            channel_stats['占客服渠道登记投诉比例'] = channel_stats['占客服渠道登记投诉比例'].apply(lambda x: f"{x:.2f}%")
            
            channel_stats['高亮'] = False
            channel_stats.loc[channel_stats.index[:3], '高亮'] = True
            channel_stats['重点关注'] = channel_stats['高亮'].apply(lambda x: '是' if x else '否')
            
            channel_stats = channel_stats.sort_values('数量', ascending=False)
            
            top_n = 10
            if len(channel_stats) > top_n:
                top_categories = channel_stats.head(top_n).copy()
                other_count = channel_stats.iloc[top_n:]['数量'].sum()
                other_percent = channel_stats.iloc[top_n:]['占比数值'].sum()
                other_row = pd.DataFrame({
                    '投诉业务类别明细': ['其他'],
                    '数量': [other_count],
                    '占客服渠道登记投诉比例': [f"{other_percent:.2f}%"],
                    '占比数值': [other_percent],
                    '高亮': [False],
                    '重点关注': ['否']
                })
                channel_stats = pd.concat([top_categories, other_row], ignore_index=True)
            
            channel_stats = channel_stats.sort_values('数量', ascending=True)
            
            with col1:
                st.dataframe(channel_stats[['投诉业务类别明细', '数量', '占客服渠道登记投诉比例', '重点关注']], use_container_width=True)
            
            with col2:
                colors = ['#f97316' if highlight else '#94a3b8' for highlight in channel_stats['高亮']]
                fig_business = go.Figure(data=[go.Bar(
                    y=channel_stats['投诉业务类别明细'],
                    x=channel_stats['数量'],
                    orientation='h',
                    marker=dict(color=colors),
                    text=[f"{num} ({pct})" for num, pct in zip(channel_stats['数量'], channel_stats['占客服渠道登记投诉比例'])],
                    textposition='auto',
                    textfont=dict(size=10)
                )])
                fig_business.update_layout(
                    title='📊 投诉工单客服渠道登记业务占比（Top 10+其他）',
                    height=400,
                    xaxis_title='工单数量',
                    yaxis_title='投诉业务类别',
                    margin=dict(l=120, r=20, t=50, b=20)
                )
                st.plotly_chart(fig_business, use_container_width=True)

        output7 = io.BytesIO()
        writer7 = pd.ExcelWriter(output7, engine='openpyxl')
        dim1_table.to_excel(writer7, index=False, sheet_name='非投诉维度')
        dim2_table.to_excel(writer7, index=False, sheet_name='投诉维度')
        if '座席员' in filtered_work_order.columns:
            agent_stats.to_excel(writer7, index=False, sheet_name='座席员维度')
        writer7.close()
        output7.seek(0)
        st.download_button(label='导出协商还款工单分析数据', data=output7,
                          file_name='协商还款工单占比分析.xlsx',
                          mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
            
        st.markdown('</div>', unsafe_allow_html=True)
    else:
        st.markdown("""
        <div style="text-align: center; padding: 5rem;">
        <h2>请上传工单 Excel 文件开始分析</h2>
        <p style="color: #6b7280;">支持 .xlsx 和 .xls 格式</p>
        </div>
        """, unsafe_allow_html=True)
