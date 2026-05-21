import streamlit as st
import pandas as pd
import numpy as np
import plotly.express as px
import re
from collections import Counter
import io
import xlsxwriter
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN

# -------------------------------------------------------------------
# 페이지 설정 
# -------------------------------------------------------------------
st.set_page_config(page_title="Protein Expression Analysis Tool", layout="wide")
st.title("🧬 Protein Expression Analysis Tool")
st.markdown("생물학 및 생명정보학 단백질 발현량 데이터 분석 전용 웹 애플리케이션입니다.")

# -------------------------------------------------------------------
# 세션 상태(State) 초기화 함수
# -------------------------------------------------------------------
def init_session_state(file_name):
    if 'current_file_id' not in st.session_state or st.session_state['current_file_id'] != file_name:
        st.session_state.clear()
        st.session_state['current_file_id'] = file_name
        st.session_state['cell_counts'] = {}
        st.session_state['use_norm'] = {}
        st.session_state['excl_kws_up'] = {}
        st.session_state['excl_kws_dn'] = {}

# -------------------------------------------------------------------
# 유틸리티 함수
# -------------------------------------------------------------------
def parse_and_group_columns(columns):
    metadata_kws = ['accession', 'description', 'coverage', 'peptide', 'psm', 'mw', 'pi', 'function', '#', 'aa']
    data_cols = [c for c in columns if not any(kw in str(c).lower() for kw in metadata_kws)]
    
    dt_cond_map = {}
    for c in data_cols:
        c_str = str(c)
        if ':' in c_str:
            dt, cond = c_str.rsplit(':', 1)
        elif ' - ' in c_str:
            dt, cond = c_str.rsplit(' - ', 1)
        elif '-' in c_str:
            dt, cond = c_str.rsplit('-', 1)
        elif '_' in c_str:
            dt, cond = c_str.rsplit('_', 1)
        else:
            words = c_str.split()
            if len(words) > 1:
                dt = " ".join(words[:-1])
                cond = words[-1]
            else:
                dt = "Unknown Data Type"
                cond = c_str
                
        dt = dt.strip()
        cond = cond.strip()
        
        if dt not in dt_cond_map:
            dt_cond_map[dt] = {}
        dt_cond_map[dt][cond] = c_str
        
    return dt_cond_map

def preprocess_dataframe(df, extract_cols):
    df_filtered = df.copy()
    for col in extract_cols:
        if col in df_filtered.columns:
            df_filtered[col] = df_filtered[col].replace('-', np.nan)
            df_filtered[col] = pd.to_numeric(df_filtered[col], errors='coerce')
            df_filtered[col] = df_filtered[col].fillna(0.000001)
            df_filtered[col] = df_filtered[col].replace(0, 0.000001)
    return df_filtered

def get_go_keywords(text_series, extra_stopwords=None):
    stopwords = {
        'the', 'is', 'in', 'at', 'of', 'and', 'a', 'to', 'for', 'with', 'as', 'by', 'on', 'an', 
        'from', 'which', 'that', 'are', 'this', 'it', 'be', 'or', 'has', 'have', 'can', 'may',
        'protein', 'function', 'putative', 'uncharacterized', 'involved', 'type', 'activity', 'cell', 'and'
    }
    if extra_stopwords:
        stopwords.update({str(w).lower() for w in extra_stopwords})
        
    all_words = []
    for text in text_series.dropna():
        words = re.findall(r'[a-z]+', str(text).lower())
        filtered_words = [w for w in words if w not in stopwords and len(w) > 2]
        all_words.extend(filtered_words)
        
    return Counter(all_words)

def generate_short_desc(df):
    df_new = df.copy()
    if 'Description' in df_new.columns:
        def extract_short(desc):
            s = str(desc)
            if ' OS=' in s:
                s = s.split(' OS=')[0]
            if ' OX=' in s:
                s = s.split(' OX=')[0]
            return s.strip()
            
        df_new['short'] = df_new['Description'].apply(extract_short)
        
        cols = df_new.columns.tolist()
        desc_idx = cols.index('Description')
        if 'short' in cols:
            cols.remove('short')
            cols.insert(desc_idx + 1, 'short')
            df_new = df_new[cols]
        
    return df_new

# -------------------------------------------------------------------
# 기사용 원료 매칭 유틸리티 함수
# -------------------------------------------------------------------
def normalize_text(s):
    if pd.isna(s) or str(s).strip() == '':
        return ''
    s = str(s).lower().strip()
    s = re.sub(r'[^a-z0-9\s\-]', '', s)
    s = re.sub(r'\s+', ' ', s)
    return s.strip()

def get_default_master_files():
    import os
    candidates = []
    # 현재 디렉토리에서 '원료' 단어가 포함된 csv, xlsx 파일 찾기
    for f in os.listdir('.'):
        if ('원료' in f or 'master' in f.lower()) and f.endswith(('.xlsx', '.xls', '.csv')):
            # 기존 복사본 원본 파일('중국기사용화장품원료목록')은 드롭다운에서 명시적으로 제외
            if "중국기사용화장품원료목록" in f:
                continue
            candidates.append(f)
    # 특정 파일이 존재하면 우선순위 정렬 또는 추가
    default_name = "중국기사용화장품원료_cleanup ver..xlsx"
    if os.path.exists(default_name) and default_name not in candidates:
        candidates.insert(0, default_name)
    return candidates

def load_cosmetic_master(file):
    fname = file.name if hasattr(file, 'name') else str(file)
    if fname.endswith('.csv'):
        try:
            df = pd.read_csv(file, encoding='utf-8')
        except UnicodeDecodeError:
            if hasattr(file, 'seek'):
                file.seek(0)
            df = pd.read_csv(file, encoding='cp949')
    else:
        df = pd.read_excel(file)
    
    drop_kws = ['최고 역사 사용량']
    drop_cols = [c for c in df.columns if any(kw in str(c) for kw in drop_kws)]
    df = df.drop(columns=drop_cols, errors='ignore')
    
    inci_col = None
    for c in df.columns:
        if 'inci' in str(c).lower() or '영문' in str(c):
            inci_col = c
            break
    if inci_col is None and len(df.columns) >= 3:
        inci_col = df.columns[2]
    
    if inci_col:
        df['정규화명'] = df[inci_col].apply(normalize_text)
    else:
        df['정규화명'] = ''
    return df, inci_col

def extract_base_name(row):
    text = ''
    if 'short' in row.index and pd.notna(row.get('short')) and str(row.get('short', '')).strip():
        text = str(row['short']).strip()
    elif 'Description' in row.index and pd.notna(row.get('Description')):
        text = str(row['Description'])
        if ' OS=' in text:
            text = text.split(' OS=')[0]
        if ' OX=' in text:
            text = text.split(' OX=')[0]
        text = text.strip()
    return text

def simplify_protein_name(base):
    if not base:
        return ''
    s = base
    patterns = [
        r'\s*isoform\s+\S+', r'\s*chain\s*\S*', r'\s*subunit\s*\S*',
        r'\s*precursor', r'\s*fragment', r'\s*variant\s*\S*',
        r'\s*homolog\s*\S*', r'\s*-like\s*\S*', r'\s*type\s+\S+',
        r'\s*\(.*?\)', r'\s*\[.*?\]'
    ]
    for p in patterns:
        s = re.sub(p, '', s, flags=re.IGNORECASE)
    s = re.sub(r'\s+', ' ', s).strip()
    return s

def build_derivative_candidates(row):
    candidates = set()
    base = str(row.get('Base_Name', ''))
    simplified = str(row.get('Simplified_Name', ''))
    
    for name in [base, simplified]:
        if not name:
            continue
        candidates.add(name.upper())
        words = name.split()
        if len(words) >= 2:
            candidates.add(words[0].upper())
        suffix_map = {
            'collagen': 'HYDROLYZED COLLAGEN',
            'keratin': 'HYDROLYZED KERATIN',
            'elastin': 'HYDROLYZED ELASTIN',
            'fibronectin': 'FIBRONECTIN',
            'albumin': 'ALBUMIN', 'catalase': 'CATALASE',
            'superoxide dismutase': 'SUPEROXIDE DISMUTASE',
            'hyaluroni': 'HYALURONIC ACID', 'transferrin': 'TRANSFERRIN',
            'lysozyme': 'LYSOZYME', 'lactoferrin': 'LACTOFERRIN',
        }
        name_lower = name.lower()
        for k, v in suffix_map.items():
            if k in name_lower:
                candidates.add(v)
    candidates.discard('')
    return '|'.join(sorted(candidates)) if candidates else ''

def classify_ingredient(inci_name):
    if not inci_name or pd.isna(inci_name):
        return '미분류'
    s = str(inci_name).lower()
    if any(k in s for k in ['peptide', 'tripeptide', 'hexapeptide', 'oligopeptide', 'dipeptide']):
        return 'Peptide'
    if any(k in s for k in ['protein', 'collagen', 'keratin', 'elastin', 'albumin', 'casein', 'silk']):
        return 'Protein/Peptide'
    if any(k in s for k in ['extract', 'flower', 'leaf', 'root', 'bark', 'seed', 'fruit']):
        return 'Plant Extract'
    if any(k in s for k in ['ferment', 'lactobacillus', 'saccharomyces', 'bifida']):
        return 'Ferment/Biotech'
    if any(k in s for k in ['acid', 'hyaluronic', 'glycolic', 'salicylic', 'ascorb']):
        return 'Acid/Active'
    if any(k in s for k in ['oil', 'butter', 'wax', 'fatty']):
        return 'Oil/Lipid'
    if any(k in s for k in ['vitamin', 'tocopherol', 'retinol', 'niacin']):
        return 'Vitamin'
    return '기타'

def run_second_match(kw_df, master_df, inci_col):
    master_norm = master_df[['정규화명']].copy()
    if inci_col:
        master_norm['INCI_orig'] = master_df[inci_col]
    else:
        master_norm['INCI_orig'] = ''
    master_norm = master_norm[master_norm['정규화명'] != ''].drop_duplicates(subset='정규화명')
    norm_set = set(master_norm['정규화명'].tolist())
    norm_to_inci = dict(zip(master_norm['정규화명'], master_norm['INCI_orig']))
    
    results = []
    for _, row in kw_df.iterrows():
        r = {
            'Accession': row.get('Accession', ''),
            'Description': row.get('Description', ''),
            'short': row.get('short', ''),
            'Base_Name': row.get('Base_Name', ''),
            'Simplified_Name': row.get('Simplified_Name', ''),
            'Candidate_Cosmetic_Name': row.get('Candidate_Cosmetic_Name', ''),
            'Match_INCI': '', 'Match_Type': 'no_match',
            'Usable_Flag': 'N', 'Comment': ''
        }
        
        norm_simp = normalize_text(row.get('Simplified_Name', ''))
        norm_base = normalize_text(row.get('Base_Name', ''))
        candidates = str(row.get('Candidate_Cosmetic_Name', '')).split('|')
        
        # Step 1: exact_simplified_match
        if norm_simp and norm_simp in norm_set:
            r['Match_INCI'] = norm_to_inci.get(norm_simp, '')
            r['Match_Type'] = 'exact_simplified_match'
            r['Usable_Flag'] = 'Y'
            r['Comment'] = 'Simplified Name 정확 일치'
        # Step 2: exact_base_match
        elif norm_base and norm_base in norm_set:
            r['Match_INCI'] = norm_to_inci.get(norm_base, '')
            r['Match_Type'] = 'exact_base_match'
            r['Usable_Flag'] = 'Y'
            r['Comment'] = 'Base Name 정확 일치'
        # Step 3: derivative_candidate_match
        else:
            matched_cand = False
            for cand in candidates:
                cand_norm = normalize_text(cand)
                if cand_norm and cand_norm in norm_set:
                    r['Match_INCI'] = norm_to_inci.get(cand_norm, '')
                    r['Match_Type'] = 'derivative_candidate_match'
                    r['Usable_Flag'] = 'Y'
                    r['Comment'] = f'파생 후보 "{cand}" 일치'
                    matched_cand = True
                    break
            # Step 4: broad_contains_match
            if not matched_cand and norm_simp:
                for mn, inci_orig in norm_to_inci.items():
                    if norm_simp in mn or mn in norm_simp:
                        r['Match_INCI'] = inci_orig
                        r['Match_Type'] = 'broad_contains_match'
                        r['Usable_Flag'] = 'Y (검토 필요)'
                        r['Comment'] = '부분 포함 매칭 (수동 검토 권장)'
                        break
        results.append(r)
    return pd.DataFrame(results)

def draw_analysis(df_plot, control_col, exp_cols, analysis_title, control_name, exp_names, dt_name, analysis_meta=None):
    st.subheader(f"📊 {analysis_title} 상세 분석")
    
    plot_cols = [control_col] + exp_cols
    valid_plot_cols = [c for c in plot_cols if c in df_plot.columns]
    
    if len(valid_plot_cols) < 2:
        st.warning("분석 데이터가 불충분합니다. 대조군과 최소 1개의 실험군을 선택해주세요.")
        return
        
    safe_ctrl_name = control_name.replace('~', '-')
    safe_exp_names = [name.replace('~', '-') for name in exp_names]
    
    l2fc_columns = []
    for exp_c, safe_exp in zip(exp_cols, safe_exp_names):
        fc_vals = df_plot[exp_c] / df_plot[control_col]
        col_name = f"Log2FC_{safe_exp}"
        df_plot[col_name] = np.log2(fc_vals)
        l2fc_columns.append(col_name)
    
    # 결측치가 있는 행을 랭킹(히트맵/Top 리스트)에서 제외
    if '_has_missing' in df_plot.columns:
        df_ranking = df_plot[~df_plot['_has_missing']].copy()
        n_excluded = int(df_plot['_has_missing'].sum())
        if n_excluded > 0:
            st.caption(f"⚠️ 결측치 포함 행 **{n_excluded}**개가 Top 리스트 및 히트맵 랭킹에서 제외되었습니다. (전체 {len(df_plot)}행 중 {len(df_ranking)}행 사용)")
    else:
        df_ranking = df_plot.copy()
    
    col_v1, col_v2 = st.columns([1.5, 1])
    
    with col_v1:
        st.markdown(f"**실험군 전체의 Log2 Fold Change 히트맵**")
        st.markdown("<small style='color:gray;'>* 컬럼(실험군)별 발현량 증감이 한눈에 비교됩니다. 붉은색: Up-regulated, 푸른색: Down-regulated</small>", unsafe_allow_html=True)
        
        heatmap_mode = st.radio(
            "히트맵 마커 선택 모드",
            ["절대값 Top N (상하위 극단치)", "Up/Down 분리 선택"],
            horizontal=True,
            key=f"heatmap_mode_{analysis_title}"
        )
        
        df_ranking['Mean_L2FC'] = df_ranking[l2fc_columns].mean(axis=1)
        
        if heatmap_mode == "절대값 Top N (상하위 극단치)":
            abs_n = st.selectbox("절대값 기준 상위 개수", [10, 30, 50, 100], index=2, key=f"hm_abs_n_{analysis_title}")
            df_ranking['Max_Abs_L2FC'] = df_ranking[l2fc_columns].abs().max(axis=1)
            top_var_df = df_ranking.sort_values(by='Max_Abs_L2FC', ascending=False).head(abs_n)
            top_var_df = top_var_df.sort_values(by='Mean_L2FC', ascending=False)
        else:
            hm_col1, hm_col2 = st.columns(2)
            up_n = hm_col1.selectbox("📈 Up-regulated 개수", [10, 30, 50, 100], index=0, key=f"hm_up_n_{analysis_title}")
            down_n = hm_col2.selectbox("📉 Down-regulated 개수", [10, 30, 50, 100], index=0, key=f"hm_dn_n_{analysis_title}")
            
            up_df = df_ranking[df_ranking['Mean_L2FC'] > 0].sort_values(by='Mean_L2FC', ascending=False).head(up_n)
            down_df = df_ranking[df_ranking['Mean_L2FC'] < 0].sort_values(by='Mean_L2FC', ascending=True).head(down_n)
            top_var_df = pd.concat([up_df, down_df])
            top_var_df = top_var_df.sort_values(by='Mean_L2FC', ascending=False)
        
        if 'Description' in top_var_df.columns:
            labels = top_var_df['Description'].apply(lambda x: str(x).split(' OS=')[0].split(' OX=')[0][:40].strip() + '...')
        elif 'Accession' in top_var_df.columns:
            labels = top_var_df['Accession'].apply(lambda x: str(x))
        else:
            labels = [f"Protein {i}" for i in range(len(top_var_df))]
            
        heatmap_data = top_var_df[l2fc_columns].set_index(labels)
        heatmap_data.columns = safe_exp_names
        
        total_markers = len(top_var_df)
        fig_heat = px.imshow(
            heatmap_data, 
            aspect="auto", 
            color_continuous_scale="RdBu_r", 
            color_continuous_midpoint=0,
            title=f"Log2FC Heatmap ({total_markers} Markers)",
            height=max(600, total_markers * 16)
        )
        st.plotly_chart(fig_heat, use_container_width=True, key=f"heatmap_{analysis_title}")
        
    with col_v2:
        st.markdown("**특정 유전자/단백질 직관적 패턴(Expression) 파악**")
        search_kw = st.text_input("엑셀 파일 내 텍스트 검색", key=analysis_title+"_search")
        if search_kw:
            mask = pd.Series(False, index=df_plot.index)
            if 'Description' in df_plot.columns:
                mask |= df_plot['Description'].str.contains(search_kw, case=False, na=False)
            if 'Accession' in df_plot.columns:
                mask |= df_plot['Accession'].str.contains(search_kw, case=False, na=False)
                
            search_res = df_plot[mask]
                
            if not search_res.empty:
                marker_data = search_res.iloc[0]
                marker_desc = marker_data['Description'] if 'Description' in df_plot.columns else marker_data.name
                
                x_labels = [safe_ctrl_name] + safe_exp_names
                plot_y = marker_data[valid_plot_cols].values
                
                fig_bar = px.bar(
                    x=x_labels, 
                    y=plot_y,
                    title=f"마커 패턴: {str(marker_desc)[:45]}...",
                    labels={'x': '조건', 'y': '발현량(Expression)'},
                    color=x_labels,
                    color_discrete_sequence=px.colors.qualitative.Pastel
                )
                fig_bar.update_layout(showlegend=False)
                st.plotly_chart(fig_bar, use_container_width=True, key=f"barchart_{analysis_title}")
            else:
                st.info("조건에 맞는 마커를 찾지 못했습니다.")
                
    st.divider()
    st.markdown("### 🔍 데이터 인사이트: Log2 Fold Change 및 유사 GO 분석")
    st.info("💡 **Log2FC 값 해설**: Log2FC 숫자는 대조군에 비해 발현량이 $2^n$ 배 증가/감소했음을 의미합니다. (ex: Log2FC가 **-7**이면 대조군에 비해 발현량이 **$2^7$ 배(128배) 더 적다**는 뜻입니다.)")
    top_n = st.selectbox("표시할 상·하위 증감 마커 개수", [10, 20, 30, 40, 50, 100], index=0, key=f"topn_{analysis_title}")
    
    fc_tabs = st.tabs([f"{exp} vs {safe_ctrl_name}" for exp in safe_exp_names])
    
    excel_up_dfs = []
    excel_down_dfs = []
    excel_up_kws = []
    excel_down_kws = []
    
    for idx, (exp_orig_name, safe_exp) in enumerate(zip(exp_names, safe_exp_names)):
        with fc_tabs[idx]:
            exp_c = exp_cols[idx]
            l2fc_col = l2fc_columns[idx]
            fc_ratio_col = f"Ratio ({safe_exp}/{safe_ctrl_name})"
            
            df_plot[fc_ratio_col] = df_plot[exp_c] / df_plot[control_col]
            df_ranking[fc_ratio_col] = df_ranking[exp_c] / df_ranking[control_col]
            df_sorted = df_ranking.sort_values(by=l2fc_col, ascending=False)
            
            up_reg = df_sorted.head(top_n).copy()
            down_reg = df_sorted.tail(top_n).sort_values(by=l2fc_col, ascending=True).copy()
            
            up_reg_max = df_sorted.head(100).copy()
            down_reg_max = df_sorted.tail(100).sort_values(by=l2fc_col, ascending=True).copy()
            
            display_cols = []
            if 'Accession' in df_plot.columns: display_cols.append('Accession')
            if 'Description' in df_plot.columns: display_cols.append('Description')
            display_cols += [fc_ratio_col, l2fc_col, exp_c, control_col]
            
            excel_up_dfs.append(up_reg_max[display_cols])
            excel_down_dfs.append(down_reg_max[display_cols])
            
            col_up, col_down = st.columns(2)
            with col_up:
                st.success(f"📈 **[Up-regulated]** 발현 증가 Top {top_n}")
                st.dataframe(up_reg[display_cols], use_container_width=True)
            with col_down:
                st.warning(f"📉 **[Down-regulated]** 발현 감소 Top {top_n}")
                st.dataframe(down_reg[display_cols], use_container_width=True)
                
            if 'Function' in df_plot.columns:
                st.markdown("#### 🧬 단백질 기능 분석 (Keyword Enrichment) - 제외 단어 동적 조절 가능")
                
                base_up_kws = get_go_keywords(up_reg['Function'])
                base_dn_kws = get_go_keywords(down_reg['Function'])
                up_top_opts = [k for k, v in base_up_kws.most_common(50)]
                dn_top_opts = [k for k, v in base_dn_kws.most_common(50)]
                
                u_key = f"up_kw_{safe_exp}"
                d_key = f"dn_kw_{safe_exp}"
                saved_ex_up = st.session_state['excl_kws_up'].get(u_key, [])
                saved_ex_dn = st.session_state['excl_kws_dn'].get(d_key, [])
                
                saved_ex_up = [w for w in saved_ex_up if w in up_top_opts]
                saved_ex_dn = [w for w in saved_ex_dn if w in dn_top_opts]
                
                exclude_col1, exclude_col2 = st.columns(2)
                user_excl_up = exclude_col1.multiselect("Up-Regulated 제외할 단어 선택", options=up_top_opts, default=saved_ex_up, key=f"exup_{safe_exp}_{analysis_title}")
                user_excl_dn = exclude_col2.multiselect("Down-Regulated 제외할 단어 선택", options=dn_top_opts, default=saved_ex_dn, key=f"exdn_{safe_exp}_{analysis_title}")
                
                st.session_state['excl_kws_up'][u_key] = user_excl_up
                st.session_state['excl_kws_dn'][d_key] = user_excl_dn
                
                final_up_kws = get_go_keywords(up_reg['Function'], extra_stopwords=user_excl_up)
                final_dn_kws = get_go_keywords(down_reg['Function'], extra_stopwords=user_excl_dn)
                
                if final_up_kws:
                    excel_up_kws.append(pd.DataFrame(final_up_kws.most_common(50), columns=['Keyword', 'Frequency']))
                else: 
                    excel_up_kws.append(pd.DataFrame())
                    
                if final_dn_kws:
                    excel_down_kws.append(pd.DataFrame(final_dn_kws.most_common(50), columns=['Keyword', 'Frequency']))
                else:
                    excel_down_kws.append(pd.DataFrame())
                
                func_col1, func_col2 = st.columns(2)
                with func_col1:
                    if final_up_kws:
                        up_df = pd.DataFrame(final_up_kws.most_common(10), columns=['Keyword', 'Frequency'])
                        fig_up_go = px.bar(up_df, x='Frequency', y='Keyword', orientation='h', title=f"Up-Regulated Keywords", color='Frequency', color_continuous_scale='Reds')
                        fig_up_go.update_layout(yaxis={'categoryorder':'total ascending'})
                        st.plotly_chart(fig_up_go, use_container_width=True, key=f"goup_{safe_exp}_{analysis_title}")
                with func_col2:
                    if final_dn_kws:
                        down_df = pd.DataFrame(final_dn_kws.most_common(10), columns=['Keyword', 'Frequency'])
                        fig_dn_go = px.bar(down_df, x='Frequency', y='Keyword', orientation='h', title=f"Down-Regulated Keywords", color='Frequency', color_continuous_scale='Blues')
                        fig_dn_go.update_layout(yaxis={'categoryorder':'total ascending'})
                        st.plotly_chart(fig_dn_go, use_container_width=True, key=f"godn_{safe_exp}_{analysis_title}")
            else:
                st.info("데이터에 'Function' 컬럼이 존재하지 않아 기능 분석을 생략합니다.")
                excel_up_kws.append(pd.DataFrame())
                excel_down_kws.append(pd.DataFrame())
                        
    st.divider()
    st.markdown("### 📥 전방위 데이터 내보내기 (다중 시트 통합 엑셀 다운로드)")
    
    export_cols = []
    if 'Accession' in top_var_df.columns: export_cols.append('Accession')
    if 'Description' in top_var_df.columns: export_cols.append('Description')
    export_cols += valid_plot_cols + l2fc_columns 
    
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
        workbook = writer.book
        short_fmt = workbook.add_format({'bg_color': '#FFFACD'})
        header_fmt = workbook.add_format({'bold': True, 'bg_color': '#D9E1F2', 'border': 1})
        value_fmt = workbook.add_format({'text_wrap': True, 'valign': 'top'})
        
        def highlight_short_col(sheet_name, df_data):
            if 'short' in df_data.columns:
                ws = writer.sheets[sheet_name]
                col_j = df_data.columns.get_loc('short')
                from xlsxwriter.utility import xl_col_to_name
                c_letter = xl_col_to_name(col_j)
                ws.set_column(f"{c_letter}:{c_letter}", 35, short_fmt)
        
        # ── Sheet 1: Summary (분석 정보 요약) ──
        summary_items = []
        if analysis_meta:
            summary_items.append(('분석 파일명', analysis_meta.get('file_name', '')))
            summary_items.append(('시트명', analysis_meta.get('sheet_name', '(단일 시트)')))
        summary_items.append(('데이터 유형', dt_name))
        summary_items.append(('분석 모드', analysis_title))
        summary_items.append(('대조군 (Control)', control_name))
        summary_items.append(('실험군 (Treatment)', ', '.join(exp_names)))
        summary_items.append(('전체 단백질/유전자 수', str(len(df_plot))))
        if '_has_missing' in df_plot.columns:
            n_miss = int(df_plot['_has_missing'].sum())
            summary_items.append(('결측치 포함 행 수', str(n_miss)))
        summary_items.append(('히트맵 마커 수', str(len(top_var_df))))
        summary_items.append(('Up/Down 추출 개수', '각 100개'))
        
        summary_df = pd.DataFrame(summary_items, columns=['항목', '값'])
        summary_df.to_excel(writer, sheet_name='Summary', index=False)
        ws_sum = writer.sheets['Summary']
        ws_sum.set_column('A:A', 25)
        ws_sum.set_column('B:B', 60)
        for row_i in range(len(summary_df)):
            ws_sum.write(row_i + 1, 0, summary_items[row_i][0], value_fmt)
            ws_sum.write(row_i + 1, 1, summary_items[row_i][1], value_fmt)
        ws_sum.write(0, 0, '항목', header_fmt)
        ws_sum.write(0, 1, '값', header_fmt)
        
        # ── Sheet 2: Heatmap (Up + Down 통합 색상 분포) ──
        df_heat_export = generate_short_desc(top_var_df[export_cols].copy())
        df_heat_export.to_excel(writer, sheet_name='Heatmap', index=False)
        ws_heat = writer.sheets['Heatmap']
        highlight_short_col('Heatmap', df_heat_export)
        
        target_indices = [df_heat_export.columns.get_loc(c) for c in l2fc_columns if c in df_heat_export.columns]
        if target_indices:
            from xlsxwriter.utility import xl_col_to_name
            first_col = xl_col_to_name(target_indices[0])
            last_col = xl_col_to_name(target_indices[-1])
            cell_range = f"{first_col}2:{last_col}{len(df_heat_export)+1}"
            ws_heat.conditional_format(cell_range, {
                'type': '3_color_scale',
                'min_color': '#4575b4',
                'mid_color': '#ffffff',
                'max_color': '#d73027'
            })
            
        # ── Sheet 3~: Up / Down 시트 (실험군별) ──
        for idx, safe_exp in enumerate(safe_exp_names):
            up_parsed = generate_short_desc(excel_up_dfs[idx])
            dn_parsed = generate_short_desc(excel_down_dfs[idx])
            
            safe_sheet_str = safe_exp[:8].replace('/', '').replace(' ', '_')
            sheet_up = f"Up_{safe_sheet_str}"
            sheet_dn = f"Down_{safe_sheet_str}"
            
            up_parsed.to_excel(writer, sheet_name=sheet_up, index=False)
            highlight_short_col(sheet_up, up_parsed)
            
            dn_parsed.to_excel(writer, sheet_name=sheet_dn, index=False)
            highlight_short_col(sheet_dn, dn_parsed)
        
        # ── Sheet: Keyword (Up/Down 통합 키워드) ──
        kw_combined_parts = []
        for idx, safe_exp in enumerate(safe_exp_names):
            kw_up = excel_up_kws[idx]
            kw_dn = excel_down_kws[idx]
            if not kw_up.empty:
                kw_up_copy = kw_up.copy()
                kw_up_copy['Direction'] = 'Up-regulated'
                kw_up_copy['Experiment'] = safe_exp
                kw_combined_parts.append(kw_up_copy)
            if not kw_dn.empty:
                kw_dn_copy = kw_dn.copy()
                kw_dn_copy['Direction'] = 'Down-regulated'
                kw_dn_copy['Experiment'] = safe_exp
                kw_combined_parts.append(kw_dn_copy)
        
        if kw_combined_parts:
            kw_combined_df = pd.concat(kw_combined_parts, ignore_index=True)
            kw_combined_df = kw_combined_df[['Experiment', 'Direction', 'Keyword', 'Frequency']]
            kw_combined_df.to_excel(writer, sheet_name='Keyword', index=False)
            
    excel_data = output.getvalue()
    clean_dt = dt_name.replace("/", "_").replace("\\", "_").replace(" ", "")
    st.download_button(
        label=f"📦 [{analysis_title}] 분석결과 엑셀 통합본 다운로드",
        data=excel_data,
        file_name=f"Full_Analyzed_Results_[{clean_dt}]_{analysis_title.replace(' ', '_')}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        key=f"dl_excel_all_{analysis_title}"
    )

# -------------------------------------------------------------------
# 메타 분석 모드 (다중 엑셀 파일 병합 + Advanced Insights + PPT Export)
# -------------------------------------------------------------------
def generate_pptx_report(summary_df, top_items, rep_up_df, rep_dn_df, kw_up, kw_dn):
    prs = Presentation()
    
    # 1. Title Slide
    title_slide = prs.slides.add_slide(prs.slide_layouts[0])
    title_slide.shapes.title.text = "다중 엑셀 메타 분석 리포트"
    title_slide.placeholders[1].text = "단백질 발현량 처리 전후(Treat) 중심 주요 마커 검토"
    
    # 2. Summary Slide (Stacked Bar Native Chart)
    slide_summary = prs.slides.add_slide(prs.slide_layouts[5])
    slide_summary.shapes.title.text = "[Insight 1] 처리 후 파일별 전체 변화(FC) 규제 요약"
    
    if not summary_df.empty:
        chart_data = CategoryChartData()
        files = summary_df['File'].unique()
        chart_data.categories = files
        
        up_counts = []
        dn_counts = []
        for f in files:
            u_val = summary_df[(summary_df['File'] == f) & (summary_df['Direction'] == 'Up-regulated')]['Count'].sum()
            d_val = summary_df[(summary_df['File'] == f) & (summary_df['Direction'] == 'Down-regulated')]['Count'].sum()
            up_counts.append(u_val)
            dn_counts.append(d_val)
            
        chart_data.add_series('Up-regulated', up_counts)
        chart_data.add_series('Down-regulated', dn_counts)
        
        x, y, cx, cy = Inches(1), Inches(1.5), Inches(8), Inches(5.5)
        chart = slide_summary.shapes.add_chart(
            XL_CHART_TYPE.COLUMN_CLUSTERED, x, y, cx, cy, chart_data
        ).chart
        chart.has_legend = True
        chart.legend.position = XL_LEGEND_POSITION.TOP
        
    # 3. Tables Slide (Repeated Genes)
    slide_rep = prs.slides.add_slide(prs.slide_layouts[5])
    slide_rep.shapes.title.text = "[Insight 3] 공통 반복 출현 단골 유전자 (Repeated)"
    
    x_up, y_up, cx_up, cy_up = Inches(0.5), Inches(1.5), Inches(4), Inches(0.5)
    x_dn, y_dn, cx_dn, cy_dn = Inches(5.0), Inches(1.5), Inches(4), Inches(0.5)
    
    def add_table_to_slide(slide, df, title, x, y, cx, cy, max_rows=12):
        tb_shape = slide.shapes.add_table(min(len(df)+1, max_rows+1), 2, x, y, cx, cy).table
        tb_shape.cell(0,0).text = title
        tb_shape.cell(0,1).text = "출현 빈도수"
        
        for i, row in df.head(max_rows).iterrows():
            tb_shape.cell(i+1, 0).text = str(row['Gene'])[:30]
            tb_shape.cell(i+1, 1).text = str(row['Occurrences'])
            
    if not rep_up_df.empty:
        add_table_to_slide(slide_rep, rep_up_df, "Up-regulated (Top 반복)", x_up, y_up, cx_up, cy_up)
    if not rep_dn_df.empty:
        add_table_to_slide(slide_rep, rep_dn_df, "Down-regulated (Top 반복)", x_dn, y_dn, cx_dn, cy_dn)
        
    # 4. Keywords Slide
    slide_kw = prs.slides.add_slide(prs.slide_layouts[5])
    slide_kw.shapes.title.text = "[Insight 4] 대통합 유사 기능 군집화 트렌드"
    
    if kw_up is not None and not kw_up.empty:
        c_data = CategoryChartData()
        c_data.categories = kw_up['Keyword'].tolist()
        c_data.add_series('Up Freq', kw_up['Frequency'].tolist())
        x, y, cx, cy = Inches(0.5), Inches(1.5), Inches(4.5), Inches(5.5)
        chart = slide_kw.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED, x, y, cx, cy, c_data).chart
        chart.has_legend = False
        
    if kw_dn is not None and not kw_dn.empty:
        c_data2 = CategoryChartData()
        c_data2.categories = kw_dn['Keyword'].tolist()
        c_data2.add_series('Down Freq', kw_dn['Frequency'].tolist())
        x, y, cx, cy = Inches(5.2), Inches(1.5), Inches(4.5), Inches(5.5)
        chart2 = slide_kw.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED, x, y, cx, cy, c_data2).chart
        chart2.has_legend = False

    output = io.BytesIO()
    prs.save(output)
    return output.getvalue()


def render_meta_analysis_mode():
    st.header("🌐 다중 엑셀 메타 분석 (Cross-Experiment Meta-Analysis)")
    st.markdown("단일 모드에서 추출된 여러 결과 엑셀(*.xlsx) 파일들을 올려, 파일 간의 변화 양상을 종합 다차원 분석합니다.")
    meta_files = st.file_uploader("분석 엑셀 파일 업로드", accept_multiple_files=True, type=['xlsx'])
    
    if meta_files and len(meta_files) > 0:
        up_dn_counts = []
        top_items_list = []
        rep_up_list = []
        rep_dn_list = []
        kw_list = []
        
        with st.spinner("다중 엑셀 데이터 추출 및 심층 병합 중입니다..."):
            for f in meta_files:
                try:
                    f_shortname = f.name[:12]
                    xls = pd.ExcelFile(f)
                    
                    # 1. & 2. 파일별 변화 요약 및 Top 변화 항목
                    u_sheets = [s for s in xls.sheet_names if s.startswith('Up_')]
                    d_sheets = [s for s in xls.sheet_names if s.startswith('Dw_')]
                    
                    for us, ds in zip(u_sheets, d_sheets):
                        u_df = pd.read_excel(xls, us)
                        d_df = pd.read_excel(xls, ds)
                        
                        exp_name = us.replace('Up_', '')
                        up_dn_counts.append({'File': f_shortname, 'Experiment': exp_name, 'Direction': 'Up-regulated', 'Count': len(u_df)})
                        up_dn_counts.append({'File': f_shortname, 'Experiment': exp_name, 'Direction': 'Down-regulated', 'Count': len(d_df)})
                        
                        # 각 파일/실험별 Top 5
                        short_col = 'short' if 'short' in u_df.columns else (u_df.columns[0] if len(u_df.columns)>0 else None)
                        if short_col and len(u_df) > 0:
                            u_top = u_df.head(5).copy()
                            u_top['File_Exp'] = f"{f_shortname}_{exp_name}"
                            top_items_list.append(u_top)
                            rep_up_list.extend(u_df[short_col].tolist())
                            
                        if short_col and len(d_df) > 0:
                            # d_df는 오름차순(음수값이 큰 것)으로 가장 아래에 있던 것을 tail로 가져왔다고 가정. 
                            # 만약 head(100)이면 첫부분이 큰 FC일수도.
                            # 단일분석에서 tail(100).sort_values(ascending=True) 로 내보냈으므로 head(5)가 가장 크게 감소한 마커임!
                            d_top = d_df.head(5).copy()
                            d_top['File_Exp'] = f"{f_shortname}_{exp_name}"
                            top_items_list.append(d_top)
                            rep_dn_list.extend(d_df[short_col].tolist())
                            
                    # 4. 기능 키워드 병합
                    us_kw = [s for s in xls.sheet_names if s.startswith('KWU')]
                    ds_kw = [s for s in xls.sheet_names if s.startswith('KWD')]
                    for us in us_kw:
                        kw = pd.read_excel(xls, us)
                        kw['Direction'] = 'Up-regulated'
                        kw_list.append(kw)
                    for ds in ds_kw:
                        kw = pd.read_excel(xls, ds)
                        kw['Direction'] = 'Down-regulated'
                        kw_list.append(kw)
                except Exception as e:
                    st.error(f"'{f.name}' 파싱 오류: {e}")
                    continue
                    
        # --- 시각화 대시보드 렌더링 ---
        sum_df = pd.DataFrame(up_dn_counts)
        st.divider()
        st.subheader("📊 [Insight 1] 파일별 전체 변화(FC) 요약 (Macro View)")
        if not sum_df.empty:
            s_agg = sum_df.groupby(['File', 'Direction'])['Count'].sum().reset_index()
            fig1 = px.bar(s_agg, x='File', y='Count', color='Direction', barmode='group', title="업로드 파일별 전체 Up/Down 단백질 판별 개수 비교", color_discrete_map={'Up-regulated':'crimson','Down-regulated':'royalblue'})
            st.plotly_chart(fig1, use_container_width=True)
            
            tot_up = sum_df[sum_df['Direction']=='Up-regulated']['Count'].sum()
            tot_dn = sum_df[sum_df['Direction']=='Down-regulated']['Count'].sum()
            st.info(f"💡 전체 종합: Treat 후 **Up-regulated({tot_up}건)** 변화 집단과 **Down-regulated({tot_dn}건)** 변화 집단이 탐지되었습니다.")
            
        st.divider()
        st.subheader("🧬 [Insight 2] 각 엑셀 파일 내 극단치(Top 5) 변화 유전자 집중")
        if top_items_list:
            top_df = pd.concat(top_items_list, ignore_index=True)
            if 'short' in top_df.columns:
                target_fc = [c for c in top_df.columns if c.startswith('Log2FC_')][0] if len([c for c in top_df.columns if c.startswith('Log2FC_')])>0 else None
                if target_fc:
                    fig2 = px.bar(top_df, x='short', y=target_fc, color='File_Exp', title="파일별 Top FC 변화 마커 상세 (short name 래핑)")
                    st.plotly_chart(fig2, use_container_width=True)
            
        st.divider()
        st.subheader("🎯 [Insight 3] 여러 실험(파일)에서 반복적으로 포착되는 단골 마커")
        rep_up_df = pd.DataFrame(Counter(rep_up_list).most_common(), columns=['Gene', 'Occurrences'])
        rep_dn_df = pd.DataFrame(Counter(rep_dn_list).most_common(), columns=['Gene', 'Occurrences'])
        rep_up_df = rep_up_df[rep_up_df['Occurrences'] > 1]
        rep_dn_df = rep_dn_df[rep_dn_df['Occurrences'] > 1]
        
        c3, c4 = st.columns(2)
        with c3:
            st.markdown("**공통적으로 상승(Up)된 핵심 마커 (2회 이상)**")
            if not rep_up_df.empty: st.dataframe(rep_up_df.head(10), use_container_width=True)
            else: st.write("공통 상승 유전자 없음")
        with c4:
            st.markdown("**공통적으로 하락(Down)된 핵심 마커 (2회 이상)**")
            if not rep_dn_df.empty: st.dataframe(rep_dn_df.head(10), use_container_width=True)
            else: st.write("공통 하락 유전자 없음")
            
        st.divider()
        st.subheader("🔬 [Insight 4] 전체 공통 기능(GO-Term) 대통합 인사이트")
        u_agg_kw = pd.DataFrame()
        d_agg_kw = pd.DataFrame()
        
        if kw_list:
            all_kw_df = pd.concat(kw_list)
            kw_agg = all_kw_df.groupby(['Direction', 'Keyword'])['Frequency'].sum().reset_index()
            c1, c2 = st.columns(2)
            with c1:
                u_agg_kw = kw_agg[kw_agg['Direction'] == 'Up-regulated'].sort_values('Frequency', ascending=False).head(15)
                if not u_agg_kw.empty:
                    fig_u = px.bar(u_agg_kw, x='Frequency', y='Keyword', orientation='h', title="통합 빈출 Up-regulated 기능", color='Frequency', color_continuous_scale='Reds')
                    fig_u.update_layout(yaxis={'categoryorder':'total ascending'})
                    st.plotly_chart(fig_u)
            with c2:
                d_agg_kw = kw_agg[kw_agg['Direction'] == 'Down-regulated'].sort_values('Frequency', ascending=False).head(15)
                if not d_agg_kw.empty:
                    fig_d = px.bar(d_agg_kw, x='Frequency', y='Keyword', orientation='h', title="통합 빈출 Down-regulated 기능", color='Frequency', color_continuous_scale='Blues')
                    fig_d.update_layout(yaxis={'categoryorder':'total ascending'})
                    st.plotly_chart(fig_d)
                    
            if not u_agg_kw.empty and not d_agg_kw.empty:
                rep_up_top = u_agg_kw.iloc[0]['Keyword']
                rep_dn_top = d_agg_kw.iloc[0]['Keyword']
                st.success(f"📌 **통합 기능 요약**: 처리(Treat) 이후 발현이 크게 증가한 단백질 군집은 대체로 **'{rep_up_top}'** 관련 기능과 높은 연관성을 띠며, 감소한 군집은 주로 **'{rep_dn_top}'** 기능과 연관된 구조적 변화를 겪었음을 시사합니다.")
                    
        # --- 통랍 Export 버튼 영역 ---
        st.divider()
        st.markdown("### 🗂️ 다차원 인사이트 결과 다운로드 (PPT / Excel)")
        e_col, p_col = st.columns(2)
        
        with e_col:
            out_xl = io.BytesIO()
            with pd.ExcelWriter(out_xl, engine='xlsxwriter') as wr:
                if not sum_df.empty: sum_df.to_excel(wr, sheet_name='전체변화량_Summary', index=False)
                if not rep_up_df.empty: rep_up_df.to_excel(wr, sheet_name='공통유전자_Up_Repeated', index=False)
                if not rep_dn_df.empty: rep_dn_df.to_excel(wr, sheet_name='공통유전자_Down_Repeated', index=False)
                if not u_agg_kw.empty: u_agg_kw.to_excel(wr, sheet_name='통합기능_Up_Keywords', index=False)
                if not d_agg_kw.empty: d_agg_kw.to_excel(wr, sheet_name='통합기능_Down_Keywords', index=False)
            xl_data = out_xl.getvalue()
            st.download_button(label="📥 인사이트 데이터 엑셀 다운로드", data=xl_data, file_name="Meta_Insights_Data.xlsx", mime="application/vnd.ms-excel", use_container_width=True)
            
        with p_col:
            ppt_data = generate_pptx_report(sum_df, top_items_list, rep_up_df, rep_dn_df, u_agg_kw, d_agg_kw)
            st.download_button(label="📊 네이티브 PPTX 자동 보고서 차트 다운로드", data=ppt_data, file_name="Meta_Analysis_Report.pptx", mime="application/vnd.openxmlformats-officedocument.presentationml.presentation", use_container_width=True)
            
    else:
        st.info("비교하고자 하는 단일 모드 추출 엑셀 파일들을 여러 개 화면 상단의 박스에 업로드하세요.")

# -------------------------------------------------------------------
# 기사용 원료 마스터 정리 모드
# -------------------------------------------------------------------
def render_master_cleanup():
    st.header("📋 기사용 원료 마스터 정리")
    st.markdown("기사용 원료 목록 파일(CSV/XLSX)을 업로드하면, 불필요 컬럼을 제거하고 정규화명·원료분류를 자동 생성합니다.")
    
    master_source = st.radio(
        "📁 기사용 원료 파일 선택 방식",
        ["기본 저장된 파일 사용", "직접 파일 업로드"],
        horizontal=True,
        key="cleanup_master_source"
    )
    
    master_file = None
    if master_source == "기본 저장된 파일 사용":
        default_files = get_default_master_files()
        if default_files:
            master_file = st.selectbox(
                "사용할 기본 파일 선택", 
                default_files, 
                key="cleanup_default_master_select"
            )
        else:
            st.warning("⚠️ 프로젝트 내에 기본 저장된 원료 마스터 파일('원료' 또는 'master'가 포함된 파일)이 존재하지 않습니다. 직접 업로드해 주세요.")
            return
    else:
        master_file = st.file_uploader("기사용 원료 파일 업로드", type=['csv', 'xlsx'], key='master_upload')
        if master_file is None:
            st.info("CSV 또는 XLSX 형식의 기사용 원료 파일을 업로드해주세요.")
            return
    
    try:
        with st.spinner("마스터 데이터 파싱 중..."):
            df, inci_col = load_cosmetic_master(master_file)
        
        master_file_name = master_file.name if hasattr(master_file, 'name') else str(master_file)
        st.success(f"✅ 파일 로드 완료: {master_file_name} ({len(df)}행)")
        
        # 순번 컬럼 확인/생성
        seq_col = None
        for c in df.columns:
            if '순번' in str(c) or c == '#':
                seq_col = c
                break
        if seq_col is None:
            df.insert(0, '순번', range(1, len(df) + 1))
            seq_col = '순번'
        
        # INCI 기반 원료기준명 = INCI 원본
        if inci_col:
            df['원료기준명'] = df[inci_col]
        else:
            df['원료기준명'] = ''
        
        # 원료분류추정
        df['원료분류추정'] = df['원료기준명'].apply(classify_ingredient)
        
        # 기사용여부, 근거, 수동검토필요, 비고 기본값
        df['기사용여부'] = 'Y'
        df['근거'] = '중국기사용화장품원료목록(2021년판) 등재'
        
        needs_review = df['정규화명'].apply(lambda x: len(x) < 3 if x else True)
        df['수동검토필요'] = needs_review.map({True: 'Y', False: 'N'})
        
        if '비고' not in df.columns:
            df['비고'] = ''
        
        # 중문명칭 컬럼 제거
        drop_zh = [c for c in df.columns if '중문' in str(c)]
        df = df.drop(columns=drop_zh, errors='ignore')
        
        # 출력 컬럼 구성
        out_cols = [seq_col]
        if inci_col and inci_col in df.columns:
            out_cols.append(inci_col)
        out_cols += ['원료기준명', '정규화명', '원료분류추정', '기사용여부', '근거', '수동검토필요', '비고']
        out_cols = [c for c in out_cols if c in df.columns]
        df_out = df[out_cols]
        
        # 분류 집계
        st.subheader("📊 원료 분류 분포")
        cls_counts = df_out['원료분류추정'].value_counts()
        col_m1, col_m2 = st.columns([1, 2])
        with col_m1:
            st.dataframe(cls_counts.reset_index().rename(columns={'index': '분류', '원료분류추정': '분류', 'count': '건수'}), use_container_width=True)
        with col_m2:
            fig = px.pie(values=cls_counts.values, names=cls_counts.index, title="원료 분류 비율")
            st.plotly_chart(fig, use_container_width=True)
        
        st.subheader("📄 마스터 정리 결과 미리보기")
        st.dataframe(df_out.head(50), use_container_width=True)
        st.caption(f"전체 {len(df_out)}행 중 상위 50행 표시")
        
        # 다운로드
        out_buf = io.BytesIO()
        with pd.ExcelWriter(out_buf, engine='openpyxl') as writer:
            df_out.to_excel(writer, sheet_name='Master', index=False)
        out_buf.seek(0)
        st.download_button(
            label="📥 01_기사용원료_마스터정리.xlsx 다운로드",
            data=out_buf.getvalue(),
            file_name="01_master_cleanup.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
    except Exception as e:
        import traceback
        st.error(f"오류: {e}")
        st.code(traceback.format_exc())

# -------------------------------------------------------------------
# short 기반 일반화 키워드 추출 모드
# -------------------------------------------------------------------
def render_keyword_extraction():
    st.header("🔑 short 기반 일반화 키워드 추출")
    st.markdown("단백질 발현량 분석 결과 XLSX (All_Data 시트)를 업로드하면, short/Description에서 일반화 키워드를 추출합니다.")
    
    kw_file = st.file_uploader("분석 결과 XLSX 업로드", type=['xlsx'], key='kw_upload')
    if kw_file is None:
        st.info("단일 분석 모드에서 내보낸 결과 XLSX 파일을 업로드해주세요.")
        return
    
    try:
        xls = pd.ExcelFile(kw_file)
        if 'All_Data' in xls.sheet_names:
            df = pd.read_excel(xls, sheet_name='All_Data')
        else:
            sheet = st.selectbox("시트 선택", xls.sheet_names, key='kw_sheet')
            df = pd.read_excel(xls, sheet_name=sheet)
        
        st.success(f"✅ 로드 완료: {kw_file.name} ({len(df)}행)")
        
        if 'Description' not in df.columns:
            st.error("'Description' 컬럼이 없습니다. 올바른 분석 결과 파일을 업로드해주세요.")
            return
        
        with st.spinner("키워드 추출 중..."):
            # short 컬럼 없으면 생성
            if 'short' not in df.columns:
                df['short'] = df['Description'].apply(
                    lambda x: str(x).split(' OS=')[0].split(' OX=')[0].strip() if pd.notna(x) else ''
                )
            
            df['Base_Name'] = df.apply(extract_base_name, axis=1)
            df['Simplified_Name'] = df['Base_Name'].apply(simplify_protein_name)
            df['일반화키워드'] = df['Simplified_Name'].apply(normalize_text)
            df['Candidate_Cosmetic_Name'] = df.apply(build_derivative_candidates, axis=1)
            df['정규화_Base_Name'] = df['Base_Name'].apply(normalize_text)
            df['정규화_Simplified_Name'] = df['Simplified_Name'].apply(normalize_text)
            df['키워드추출근거'] = df.apply(
                lambda r: 'short 컬럼 사용' if (pd.notna(r.get('short')) and str(r.get('short', '')).strip()) else 'Description에서 추출',
                axis=1
            )
        
        out_cols = ['Accession', 'Description', 'short']
        if 'Function' in df.columns:
            out_cols.append('Function')
        out_cols += ['Base_Name', 'Simplified_Name', '일반화키워드', 'Candidate_Cosmetic_Name', '정규화_Base_Name', '정규화_Simplified_Name', '키워드추출근거']
        out_cols = [c for c in out_cols if c in df.columns]
        df_out = df[out_cols]
        
        st.subheader("📄 키워드 추출 결과 미리보기")
        st.dataframe(df_out.head(50), use_container_width=True)
        st.caption(f"전체 {len(df_out)}행 중 상위 50행 표시")
        
        # 후보명 분포
        all_cands = []
        for c in df_out['Candidate_Cosmetic_Name'].dropna():
            all_cands.extend([x.strip() for x in str(c).split('|') if x.strip()])
        if all_cands:
            cand_counts = Counter(all_cands).most_common(20)
            st.subheader("📊 화장품 후보명 빈출 Top 20")
            cand_df = pd.DataFrame(cand_counts, columns=['후보명', '빈도'])
            fig = px.bar(cand_df, x='빈도', y='후보명', orientation='h', color='빈도', color_continuous_scale='Viridis')
            fig.update_layout(yaxis={'categoryorder': 'total ascending'})
            st.plotly_chart(fig, use_container_width=True)
        
        # ── 원본 데이터 + 키워드 컬럼 병합 시트 준비 ──
        new_kw_cols = ['Base_Name', 'Simplified_Name', '일반화키워드', 'Candidate_Cosmetic_Name', '정규화_Base_Name', '정규화_Simplified_Name', '키워드추출근거']
        new_kw_cols = [c for c in new_kw_cols if c in df.columns]
        # 원본 컬럼 (키워드 분석 전 원래 컬럼들)
        orig_cols = [c for c in df.columns if c not in new_kw_cols]
        df_merged = df[orig_cols + new_kw_cols].copy()
        
        out_buf = io.BytesIO()
        with pd.ExcelWriter(out_buf, engine='xlsxwriter') as writer:
            workbook = writer.book
            
            # Sheet 1: Keywords (기존 추출 결과)
            df_out.to_excel(writer, sheet_name='Keywords', index=False)
            
            # Sheet 2: 원본+키워드 (원본 서식 유지 + 키워드 컬럼 추가 + color distribution)
            df_merged.to_excel(writer, sheet_name='원본+키워드', index=False)
            ws_merged = writer.sheets['원본+키워드']
            
            # Log2FC 컬럼 찾아서 conditional formatting 적용
            l2fc_indices = [df_merged.columns.get_loc(c) for c in df_merged.columns if c.startswith('Log2FC')]
            if l2fc_indices:
                from xlsxwriter.utility import xl_col_to_name
                first_col = xl_col_to_name(l2fc_indices[0])
                last_col = xl_col_to_name(l2fc_indices[-1])
                cell_range = f"{first_col}2:{last_col}{len(df_merged)+1}"
                ws_merged.conditional_format(cell_range, {
                    'type': '3_color_scale',
                    'min_color': '#4575b4',
                    'mid_color': '#ffffff',
                    'max_color': '#d73027'
                })
            
            # 키워드 컬럼 시각적 구분 (연한 노랑 배경)
            kw_fmt = workbook.add_format({'bg_color': '#FFFACD'})
            for kc in new_kw_cols:
                if kc in df_merged.columns:
                    from xlsxwriter.utility import xl_col_to_name
                    col_idx = df_merged.columns.get_loc(kc)
                    col_letter = xl_col_to_name(col_idx)
                    ws_merged.set_column(f"{col_letter}:{col_letter}", 30, kw_fmt)
        
        out_buf.seek(0)
        st.download_button(
            label="📥 02_short기반_일반화키워드추출.xlsx 다운로드",
            data=out_buf.getvalue(),
            file_name="02_keyword_extraction.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
    except Exception as e:
        import traceback
        st.error(f"오류: {e}")
        st.code(traceback.format_exc())

# -------------------------------------------------------------------
# 기사용 원료 2차 매칭 모드
# -------------------------------------------------------------------
def render_second_match_mode():
    st.header("🔗 기사용 원료 2차 매칭")
    st.markdown("기사용 원료 마스터(CSV/XLSX)와 키워드 추출 결과(XLSX)를 동시 업로드하여 5단계 계층적 매칭을 수행합니다.")
    
    col_u1, col_u2 = st.columns(2)
    with col_u1:
        master_source = st.radio(
            "📁 기사용 원료 파일 선택 방식",
            ["기본 저장된 파일 사용", "직접 파일 업로드"],
            horizontal=True,
            key="match_master_source"
        )
        
        master_file = None
        if master_source == "기본 저장된 파일 사용":
            default_files = get_default_master_files()
            if default_files:
                master_file = st.selectbox(
                    "사용할 기본 파일 선택", 
                    default_files, 
                    key="match_default_master_select"
                )
            else:
                st.warning("⚠️ 프로젝트 내에 기본 저장된 원료 마스터 파일('원료' 또는 'master'가 포함된 파일)이 존재하지 않습니다. 직접 업로드해 주세요.")
        else:
            master_file = st.file_uploader("📁 기사용 원료 마스터 파일", type=['csv', 'xlsx'], key='match_master')
            
    with col_u2:
        kw_file = st.file_uploader("📁 키워드 추출 결과 XLSX", type=['xlsx'], key='match_kw')
    
    if master_file is None or kw_file is None:
        st.info("마스터 파일과 키워드 추출 결과 파일을 모두 업로드해주세요.")
        return
    
    try:
        # ── 시트 선택 ──
        xls = pd.ExcelFile(kw_file)
        available_sheets = xls.sheet_names
        if len(available_sheets) > 1:
            selected_kw_sheet = st.selectbox(
                "📄 분석할 시트 선택", available_sheets,
                key='match_kw_sheet_select'
            )
        else:
            selected_kw_sheet = available_sheets[0]
        
        with st.spinner("파일 로드 및 매칭 수행 중..."):
            master_df, inci_col = load_cosmetic_master(master_file)
            kw_df = pd.read_excel(xls, sheet_name=selected_kw_sheet)
            
            # 원본 컬럼 중 Log2FC 컬럼 감지 (원본 color 서식 보존 용도)
            orig_l2fc_cols = [c for c in kw_df.columns if c.startswith('Log2FC')]
            
            result_df = run_second_match(kw_df, master_df, inci_col)
        
        st.success(f"✅ 매칭 완료: {len(result_df)}건 처리 (시트: {selected_kw_sheet})")
        
        # Match_Type 집계 카드
        st.subheader("📊 매칭 유형별 집계")
        type_counts = result_df['Match_Type'].value_counts()
        
        metric_cols = st.columns(min(len(type_counts), 5))
        type_labels = {
            'exact_simplified_match': ('🎯 Simplified 정확', 'green'),
            'exact_base_match': ('✅ Base 정확', 'blue'),
            'derivative_candidate_match': ('🧪 파생 후보', 'orange'),
            'broad_contains_match': ('🔍 부분 포함', 'yellow'),
            'no_match': ('❌ 미매칭', 'red')
        }
        for i, (mtype, count) in enumerate(type_counts.items()):
            label, _ = type_labels.get(mtype, (mtype, 'gray'))
            pct = f"{count/len(result_df)*100:.1f}%"
            metric_cols[i % len(metric_cols)].metric(label=label, value=count, delta=pct)
        
        # 매칭률 요약
        matched = result_df[result_df['Match_Type'] != 'no_match']
        match_rate = len(matched) / len(result_df) * 100 if len(result_df) > 0 else 0
        if match_rate >= 50:
            st.success(f"📌 전체 매칭률: **{match_rate:.1f}%** ({len(matched)}/{len(result_df)}건)")
        else:
            st.warning(f"📌 전체 매칭률: **{match_rate:.1f}%** ({len(matched)}/{len(result_df)}건) — synonym dictionary 추가를 검토해보세요.")
        
        # 결과 미리보기
        st.subheader("📄 2차 매칭 결과 미리보기")
        
        view_filter = st.radio("필터", ["전체", "매칭됨만", "미매칭만"], horizontal=True, key='match_filter')
        if view_filter == "매칭됨만":
            display_df = result_df[result_df['Match_Type'] != 'no_match']
        elif view_filter == "미매칭만":
            display_df = result_df[result_df['Match_Type'] == 'no_match']
        else:
            display_df = result_df
        
        st.dataframe(display_df.head(100), use_container_width=True)
        st.caption(f"표시: {min(100, len(display_df))}/{len(display_df)}행")
        
        # ── Export 데이터 준비 ──
        # MatchResult 시트: 원본 kw_df + 매칭 컬럼 (Match_INCI, 키워드추출근거 제외)
        export_match_cols = ['Match_Type', 'Usable_Flag', 'Comment']
        df_main = kw_df.copy()
        # 키워드추출근거 컬럼 제거
        if '키워드추출근거' in df_main.columns:
            df_main = df_main.drop(columns=['키워드추출근거'])
        # 매칭 결과 컬럼 추가
        for mc in export_match_cols:
            if mc in result_df.columns:
                df_main[mc] = result_df[mc].values
        # no_match → '-'
        if 'Match_Type' in df_main.columns:
            df_main['Match_Type'] = df_main['Match_Type'].replace('no_match', '-')
        
        # 요약_매칭됨 시트용
        summary_cols = []
        if 'Accession' in df_main.columns: summary_cols.append('Accession')
        if 'short' in df_main.columns: summary_cols.append('short')
        summary_cols += orig_l2fc_cols
        summary_cols += [mc for mc in export_match_cols if mc in df_main.columns]
        
        df_summary_matched = df_main[df_main['Match_Type'] != '-'][summary_cols].copy() if 'Match_Type' in df_main.columns else pd.DataFrame()
        
        # TypeSummary 데이터
        match_type_desc = {
            'no_match': '기사용리스트 매칭되는 단어 없음',
            'derivative_candidate_match': '기사용리스트 일부에 매칭되는 단어 존재',
            'broad_contains_match': '단어의 일부가 기사용리스트 매칭',
            'exact_simplified_match': '기사용리스트에 정확히 매칭',
            'exact_base_match': '기사용리스트에 정확히 매칭 (Base Name)',
        }
        type_summary_df = type_counts.reset_index()
        type_summary_df.columns = ['Match_Type', 'Count']
        type_summary_df['설명'] = type_summary_df['Match_Type'].map(match_type_desc).fillna('')
        
        # ── Excel Export ──
        out_buf = io.BytesIO()
        with pd.ExcelWriter(out_buf, engine='xlsxwriter') as writer:
            workbook = writer.book
            from xlsxwriter.utility import xl_col_to_name
            
            def apply_usable_flag_fmt(ws, df_target):
                """Usable_Flag Y/N 색상만 적용 (유일하게 허용되는 color)"""
                if 'Usable_Flag' not in df_target.columns:
                    return
                ui = df_target.columns.get_loc('Usable_Flag')
                ul = xl_col_to_name(ui)
                ur = f"{ul}2:{ul}{len(df_target)+1}"
                ws.conditional_format(ur, {
                    'type': 'text', 'criteria': 'containing', 'value': 'Y',
                    'format': workbook.add_format({'bg_color': '#C6EFCE', 'font_color': '#006100'})
                })
                ws.conditional_format(ur, {
                    'type': 'cell', 'criteria': '==', 'value': '"N"',
                    'format': workbook.add_format({'bg_color': '#FFC7CE', 'font_color': '#9C0006'})
                })
            
            def apply_l2fc_color(ws, df_target, l2fc_cols):
                """원본 Log2FC 컬럼의 3색 스케일 서식 보존"""
                l2fc_idxs = [df_target.columns.get_loc(c) for c in l2fc_cols if c in df_target.columns]
                if l2fc_idxs:
                    fc = xl_col_to_name(l2fc_idxs[0])
                    lc = xl_col_to_name(l2fc_idxs[-1])
                    ws.conditional_format(f"{fc}2:{lc}{len(df_target)+1}", {
                        'type': '3_color_scale',
                        'min_color': '#4575b4',
                        'mid_color': '#ffffff',
                        'max_color': '#d73027'
                    })
            
            # Sheet 1: MatchResult (원본 데이터 + 매칭 컬럼, 키워드추출근거·Match_INCI 제외)
            df_main.to_excel(writer, sheet_name='MatchResult', index=False)
            ws_main = writer.sheets['MatchResult']
            apply_usable_flag_fmt(ws_main, df_main)
            if orig_l2fc_cols:
                apply_l2fc_color(ws_main, df_main, orig_l2fc_cols)
            # short 컬럼 폭
            if 'short' in df_main.columns:
                ws_main.set_column(df_main.columns.get_loc('short'), df_main.columns.get_loc('short'), 40)
            
            # Sheet 2: TypeSummary (매칭 유형별 집계 + 설명)
            type_summary_df.to_excel(writer, sheet_name='TypeSummary', index=False)
            ws_ts = writer.sheets['TypeSummary']
            ws_ts.set_column('A:A', 30)
            ws_ts.set_column('B:B', 10)
            ws_ts.set_column('C:C', 45)
            
            # Sheet 3: MatchSummary (Accession, short, Log2FC, 매칭 컬럼 — 매칭된 행만)
            if not df_summary_matched.empty:
                df_summary_matched.to_excel(writer, sheet_name='MatchSummary', index=False)
                ws_matched = writer.sheets['MatchSummary']
                apply_usable_flag_fmt(ws_matched, df_summary_matched)
                if orig_l2fc_cols:
                    apply_l2fc_color(ws_matched, df_summary_matched, orig_l2fc_cols)
                if 'short' in df_summary_matched.columns:
                    ws_matched.set_column(df_summary_matched.columns.get_loc('short'), df_summary_matched.columns.get_loc('short'), 40)
        
        out_buf.seek(0)
        st.download_button(
            label="📥 03_2차매칭결과.xlsx 다운로드",
            data=out_buf.getvalue(),
            file_name="03_match_result.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
    except Exception as e:
        import traceback
        st.error(f"오류: {e}")
        st.code(traceback.format_exc())

# -------------------------------------------------------------------
# 애플리케이션 시작 흐름 제어 (사이드바 메뉴)
# -------------------------------------------------------------------
app_mode = st.sidebar.radio("🔎 분석 모드 선택", [
    "1. 단일 데이터 정밀 분석",
    "2. 다중 데이터 통합 메타 분석",
    "3. 기사용 원료 마스터 정리",
    "4. short 기반 일반화 키워드 추출",
    "5. 기사용 원료 2차 매칭"
])

if app_mode == "1. 단일 데이터 정밀 분석":
    st.sidebar.header("📁 데이터 파일 업로드")
    uploaded_file = st.sidebar.file_uploader("단백질 데이터 파일 업로드 (CSV/Excel)", type=['csv', 'xlsx'])

    if uploaded_file is not None:
        init_session_state(uploaded_file.name)
        
        try:
            selected_sheet = None
            sheet_names = []
            with st.spinner('데이터 추출 파싱 중...'):
                if uploaded_file.name.endswith('.csv'):
                    df_raw = pd.read_csv(uploaded_file)
                else:
                    xls = pd.ExcelFile(uploaded_file)
                    sheet_names = xls.sheet_names
                    if len(sheet_names) > 1:
                        selected_sheet = st.sidebar.selectbox("📄 시트 선택", sheet_names, key="sheet_select")
                        df_raw = pd.read_excel(xls, sheet_name=selected_sheet)
                        st.info(f"📄 선택된 시트: **{selected_sheet}** (전체 {len(sheet_names)}개 시트 중)")
                    else:
                        df_raw = pd.read_excel(xls)
                    
            st.success(f"파일 불러오기 완료: {uploaded_file.name}")
            
            with st.expander("📌 파일 Data Preview (행 앞부분)"):
                st.dataframe(df_raw.head(5))
                
            dt_cond_map = parse_and_group_columns(df_raw.columns)
            
            if not dt_cond_map:
                st.error("컬럼 구분에 실패했습니다.")
                st.stop()
                
            data_types_keys = list(dt_cond_map.keys())
            st.sidebar.header("📊 2. 데이터 유형 선택")
            selected_data_type = st.sidebar.selectbox("타입 선택:", data_types_keys)
            
            condition_dict = dt_cond_map[selected_data_type]
            conditions_list = list(condition_dict.keys())
            
            st.sidebar.header("🧪 3. 대조군 및 실험군 구성")
            if len(conditions_list) < 2:
                st.error(f"'{selected_data_type}' 유형에 해당되는 조건군이 2개 미만입니다.")
                st.stop()
                
            control_group = st.sidebar.selectbox("대조군(Control Group) 지정", conditions_list, index=0)
            experimental_groups = st.sidebar.multiselect(
                "실험군(Experimental Group) 다중 지정", 
                [c for c in conditions_list if c != control_group], 
                default=[c for c in conditions_list if c != control_group][:2]
            )
            
            st.sidebar.header("🧫 4. 세포 수(Cell Count) 정규화 지정")
            st.sidebar.markdown("정규화 **적용을 켤** 그룹과 분할할 **세포 수**를 넣으세요.")
            
            selected_groups = [control_group] + experimental_groups
            for idx, cond in enumerate(selected_groups):
                safe_cond_ui = cond.replace('~', '-')
                saved_chk = st.session_state['use_norm'].get(cond, False)
                saved_cnt = st.session_state['cell_counts'].get(cond, 0.0)
                
                curr_chk = st.sidebar.checkbox(f"[{safe_cond_ui}] 정규화 ON", value=saved_chk, key=f"chk_norm_{safe_cond_ui}")
                st.session_state['use_norm'][cond] = curr_chk
                
                if curr_chk:
                    curr_cnt = st.sidebar.number_input(f" 👉 {safe_cond_ui} 세포수", value=float(saved_cnt), step=0.1, key=f"cnt_norm_{safe_cond_ui}")
                    st.session_state['cell_counts'][cond] = curr_cnt

            control_col = condition_dict[control_group]
            exp_cols = [condition_dict[exp] for exp in experimental_groups]
            
            required_cols = [control_col] + exp_cols
            
            missing_or_dash = 0
            missing_mask = pd.Series(False, index=df_raw.index)
            for c in required_cols:
                if c in df_raw.columns:
                    is_missing = df_raw[c].isna() | df_raw[c].astype(str).isin(['-', 'None', '', 'nan'])
                    missing_or_dash += is_missing.sum()
                    missing_mask |= is_missing
                    
            df_cleaned = preprocess_dataframe(df_raw, required_cols)
            df_cleaned['_has_missing'] = missing_mask.values
            
            n_missing_rows = int(missing_mask.sum())
            if missing_or_dash > 0:
                st.info(f"💡 데이터 무결성 체크: 선택된 그룹 내에 결측치(비어있거나 '-' 등)가 총 **{missing_or_dash}**개(해당 행 **{n_missing_rows}**개) 감지되었습니다. 결측치가 포함된 행은 히트맵 및 Top 랭킹 리스트에서 **제외**됩니다.")
            
            tab_raw, tab_norm = st.tabs([
                "🔬 기본 비교 분석 (Raw)", 
                "🧬 세포 수 정규화 기준 분석 (Normalized)"
            ])
            
            with tab_raw:
                if experimental_groups:
                    _meta_raw = {
                        'file_name': uploaded_file.name,
                        'sheet_name': selected_sheet if len(sheet_names) > 1 else '(단일 시트)',
                    }
                    draw_analysis(df_cleaned.copy(), control_col, exp_cols, "기초 발현량 데이터 측정", control_group, experimental_groups, selected_data_type, analysis_meta=_meta_raw)
                else:
                    st.info("실험군 추가 지정 시 분석이 시작됩니다.")
                    
            with tab_norm:
                zero_value_conds = [c.replace('~','-') for c in selected_groups if st.session_state['use_norm'].get(c, False) and st.session_state['cell_counts'].get(c, 0.0) == 0.0]
                if zero_value_conds:
                    st.error(f"🚨 **세포 수가 0으로 지정되었습니다.** 에러 우려가 있으므로 분석이 차단되었습니다.\n- 해당 그룹: {', '.join(zero_value_conds)}")
                else:
                    df_normalized = df_cleaned.copy()
                    any_norm_applied = False
                    
                    if st.session_state['use_norm'].get(control_group, False) and st.session_state['cell_counts'].get(control_group, 0) > 0:
                        df_normalized[control_col] = df_normalized[control_col] / st.session_state['cell_counts'][control_group]
                        any_norm_applied = True
                        
                    for exp_name, exp_orig_col in zip(experimental_groups, exp_cols):
                        if st.session_state['use_norm'].get(exp_name, False) and st.session_state['cell_counts'].get(exp_name, 0) > 0:
                            df_normalized[exp_orig_col] = df_normalized[exp_orig_col] / st.session_state['cell_counts'][exp_name]
                            any_norm_applied = True
                            
                    if not any_norm_applied:
                        st.warning("정규화가 체크된 항목이 없으므로, 현재 결과는 Tab 1과 완전히 동일합니다.")
                        
                    if experimental_groups:
                        _meta_norm = {
                            'file_name': uploaded_file.name,
                            'sheet_name': selected_sheet if len(sheet_names) > 1 else '(단일 시트)',
                        }
                        draw_analysis(df_normalized, control_col, exp_cols, "커스텀 정규화(Normalized) 적용 분석", control_group, experimental_groups, selected_data_type, analysis_meta=_meta_norm)
                        
        except Exception as e:
            import traceback
            st.error(f"오류가 발생했습니다: {str(e)}")
            st.sidebar.error(traceback.format_exc())
    else:
        st.info("좌측 메뉴에서 데이터 엑셀/CSV를 업로드하시면 단일 정밀 분석이 시작됩니다.")
elif app_mode == "2. 다중 데이터 통합 메타 분석":
    render_meta_analysis_mode()
elif app_mode == "3. 기사용 원료 마스터 정리":
    render_master_cleanup()
elif app_mode == "4. short 기반 일반화 키워드 추출":
    render_keyword_extraction()
elif app_mode == "5. 기사용 원료 2차 매칭":
    render_second_match_mode()
