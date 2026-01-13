import streamlit as st
import pandas as pd
import io
import os

# -----------------------------------------------------------------------------
# 1. 페이지 설정
# -----------------------------------------------------------------------------
st.set_page_config(page_title="원본 데이터 탐색기", layout="wide", page_icon="🔍")

st.title("🔍 원본 데이터 구조 및 품질 탐색")
st.markdown("""
**데이터 파일의 3가지 핵심 시트(`최종리스트`, `계획`, `실적`)를 정밀 검사합니다.**
* **1번 시트(최종리스트)**는 **'공사명'** 컬럼까지만 분석합니다.
* 데이터의 크기, 결측치, 그리고 **각 컬럼별 고유값(Unique Values)** 분포를 확인하세요.
""")

# -----------------------------------------------------------------------------
# [경로 설정] 상대 경로로 변경 (어디서 실행하든 동작하도록)
# -----------------------------------------------------------------------------
# 1. 현재 이 파일의 위치(pages 폴더)를 찾음
current_dir = os.path.dirname(os.path.abspath(__file__))

# 2. 한 단계 위(프로젝트 루트)로 올라감
project_root = os.path.dirname(current_dir)

# 3. data 폴더 안의 엑셀 파일 경로 생성
BASE_FILE_PATH = os.path.join(project_root, "data", "20260113-구간별사후경제성검토_전산자료요청양식.xlsx")

# (디버깅용 - 경로 확인 필요시 주석 해제)
# st.write(f"📂 데이터 경로: {BASE_FILE_PATH}")


# -----------------------------------------------------------------------------
# 2. 데이터 로드 (Raw Data)
# -----------------------------------------------------------------------------
@st.cache_data
def load_raw_data(file_path):
    if not os.path.exists(file_path):
        st.error(f"❌ 파일을 찾을 수 없습니다: {file_path}")
        return None, None, None

    try:
        # 전처리 없이 Raw 상태 확인을 위해 그대로 로드
        df_final = pd.read_excel(file_path, sheet_name='최종리스트')
        df_plan = pd.read_excel(file_path, sheet_name='구간별계획판매량')
        df_actual = pd.read_excel(file_path, sheet_name='구간별실제판매량')
        
        # 컬럼명 공백 제거 (안전장치)
        for df in [df_final, df_plan, df_actual]:
            df.columns = [str(c).strip() for c in df.columns]
            
    except Exception as e:
        st.error(f"❌ 엑셀 로드 오류: {e}")
        return None, None, None

    return df_final, df_plan, df_actual

df_final, df_plan, df_actual = load_raw_data(BASE_FILE_PATH)

# -----------------------------------------------------------------------------
# 3. 공통 분석 함수 (고유값 분석 기능 추가됨!)
# -----------------------------------------------------------------------------
def analyze_dataframe(df, name):
    st.markdown(f"### 📄 {name}")
    
    # 1. 요약 지표
    rows, cols = df.shape
    total_nulls = df.isnull().sum().sum()
    duplicates = df.duplicated().sum()
    
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("총 행(Row) 수", f"{rows:,} 개")
    c2.metric("총 열(Column) 수", f"{cols} 개")
    c3.metric("총 결측치(Null)", f"{total_nulls:,} 개", delta_color="inverse", delta=f"{total_nulls}")
    c4.metric("중복된 행", f"{duplicates:,} 개", delta_color="inverse", delta=f"{duplicates}")
    
    st.divider()

    # 2. 데이터 미리보기 & 컬럼 정보
    col_left, col_right = st.columns([2, 1])
    
    with col_left:
        st.subheader("👀 데이터 미리보기 (Top 5)")
        st.dataframe(df.head(), use_container_width=True)
        
        numeric_cols = df.select_dtypes(include=['number']).columns
        if not numeric_cols.empty:
            st.subheader("📉 기초 통계량 (수치형 데이터)")
            st.dataframe(df.describe(), use_container_width=True)

    with col_right:
        st.subheader("ℹ️ 컬럼 상세 정보")
        info_df = pd.DataFrame({
            'Data Type': df.dtypes,
            'Non-Null Count': df.count(),
            'Null Count': df.isnull().sum(),
            'Null %': (df.isnull().sum() / len(df) * 100).round(1)
        })
        st.dataframe(
            info_df.style.highlight_between(left=0.1, right=100, subset=['Null %'], color='#ffcdd2'),
            use_container_width=True,
            height=400
        )
        
    # -------------------------------------------------------------------------
    # 3. [추가됨] 고유값(Unique Values) 심층 분석
    # -------------------------------------------------------------------------
    st.divider()
    st.subheader("🔬 컬럼별 고유값(Unique Values) 심층 분석")
    st.info("각 컬럼에 어떤 값들이 들어있는지, 이상한 값은 없는지 확인해보세요.")

    # (1) 전체 컬럼 고유값 개수 요약
    unique_summary = pd.DataFrame({
        '컬럼명': df.columns,
        '고유값 개수': [df[col].nunique() for col in df.columns],
        '데이터 타입': [str(df[col].dtype) for col in df.columns],
        '예시 값 (Top 1)': [df[col].mode().iloc[0] if not df[col].mode().empty else '-' for col in df.columns]
    }).sort_values('고유값 개수')
    
    with st.expander("📊 전체 컬럼 고유값 개수 요약표 보기"):
        st.dataframe(unique_summary, use_container_width=True, hide_index=True)

    # (2) 개별 컬럼 상세 조회 (Selectbox)
    c_sel1, c_sel2 = st.columns([1, 2])
    with c_sel1:
        selected_col = st.selectbox(f"상세 확인할 컬럼을 선택하세요 ({name})", df.columns)
    
    with c_sel2:
        if selected_col:
            n_unique = df[selected_col].nunique()
            st.markdown(f"**선택된 컬럼:** `{selected_col}` (고유값: {n_unique:,}개)")
            
            # 빈도수 계산 (NaN 포함)
            val_counts = df[selected_col].value_counts(dropna=False).reset_index()
            val_counts.columns = [selected_col, '빈도수(Count)']
            val_counts['비중(%)'] = (val_counts['빈도수(Count)'] / len(df) * 100).round(2)
            
            # 너무 많으면 Top 50만 표시
            if n_unique > 50:
                st.warning(f"⚠️ 고유값이 너무 많아 상위 50개만 표시합니다.")
                st.dataframe(val_counts.head(50), use_container_width=True, height=300)
            else:
                st.dataframe(val_counts, use_container_width=True)

# -----------------------------------------------------------------------------
# 4. 탭 구성 및 실행
# -----------------------------------------------------------------------------
if df_final is not None:
    tab1, tab2, tab3 = st.tabs([
        "📋 1. 최종리스트 (Meta)", 
        "📅 2. 계획판매량 (Plan)", 
        "📈 3. 실제판매량 (Actual)"
    ])

    # [Tab 1] 최종리스트 (공사명까지만 자르기)
    with tab1:
        st.info("이 시트는 각 공사 건에 대한 기본 정보를 담고 있습니다. ('공사명' 열까지만 표시)")
        
        target_col = '공사명'
        if target_col in df_final.columns:
            col_idx = df_final.columns.get_loc(target_col)
            df_final_cut = df_final.iloc[:, :col_idx+1]
        else:
            st.warning(f"⚠️ '{target_col}' 컬럼을 찾을 수 없어 전체 데이터를 표시합니다.")
            df_final_cut = df_final
            
        analyze_dataframe(df_final_cut, "최종리스트 시트 분석")

    # [Tab 2] 계획판매량
    with tab2:
        st.info("이 시트는 공사 구간별 월별/연간 계획 물량과 '공급예정일자'를 담고 있습니다.")
        analyze_dataframe(df_plan, "구간별 계획판매량 분석")
        
        if '공급예정일자' in df_plan.columns:
            st.caption("※ 팁: '공급예정일자'의 고유값들을 확인해서 날짜 형식이 일관된지 확인해보세요.")

    # [Tab 3] 실제판매량
    with tab3:
        st.info("이 시트는 실제 발생한 매출 데이터를 담고 있습니다.")
        analyze_dataframe(df_actual, "구간별 실제판매량 분석")
        
        if '매출년월' in df_actual.columns:
             st.caption("※ 팁: '매출년월'의 고유값들을 확인해서 이상한 월(Month)이 없는지 확인해보세요.")