import streamlit as st
import pandas as pd
import numpy as np
import os

# -----------------------------------------------------------------------------
# 1. 페이지 설정
# -----------------------------------------------------------------------------
st.set_page_config(page_title="경제성 분석 결과", layout="wide", page_icon="📊")

st.title("📊 [Data] 구간별 경제성 분석 결과")
st.markdown("데이터를 클릭하여 정렬하거나, 우측 상단 돋보기를 눌러 검색하세요.")

# -----------------------------------------------------------------------------
# [경로 설정] 상대 경로로 변경 (어디서 실행하든 동작하도록)
# -----------------------------------------------------------------------------
# 1. 현재 이 파일(02.py)의 위치(pages 폴더)를 찾음
current_dir = os.path.dirname(os.path.abspath(__file__))

# 2. 한 단계 위(프로젝트 루트)로 올라감
project_root = os.path.dirname(current_dir)

# 3. data 폴더 안의 엑셀 파일 경로 생성
FILE_PATH = os.path.join(project_root, "data", "20260113-구간별사후경제성검토_전산자료요청양식.xlsx")

# (디버깅용 - 경로 확인 필요시 주석 해제)
# st.write(f"📂 데이터 경로: {FILE_PATH}")


# -----------------------------------------------------------------------------
# 2. 데이터 로드 및 전처리
# -----------------------------------------------------------------------------
@st.cache_data
def load_data(file_path):
    if not os.path.exists(file_path):
        st.error(f"❌ 파일을 찾을 수 없습니다: {file_path}")
        return None

    try:
        df_meta = pd.read_excel(file_path, sheet_name='최종리스트')
        df_plan = pd.read_excel(file_path, sheet_name='구간별계획판매량')
        df_actual = pd.read_excel(file_path, sheet_name='구간별실제판매량')
    except Exception as e:
        st.error(f"엑셀 로드 실패: {e}")
        return None

    # 컬럼 정리
    for df in [df_meta, df_plan, df_actual]:
        df.columns = [str(c).strip() for c in df.columns]
        if '공사관리번호' in df.columns:
            df['공사관리번호'] = df['공사관리번호'].astype(str).str.strip()

    # 날짜 처리
    if '공급예정일자' in df_plan.columns:
        df_plan['date_str'] = df_plan['공급예정일자'].astype(str).str.strip().str.replace('.', '')
        df_plan['start_date'] = pd.to_datetime(df_plan['date_str'], format='%Y%m%d', errors='coerce')
    
    if '매출년월' in df_actual.columns:
        df_actual['date_str'] = df_actual['매출년월'].astype(str).str.strip().str.replace('.', '')
        df_actual['sale_date'] = pd.to_datetime(df_actual['date_str'], format='%Y%m', errors='coerce')

    # 집계
    agg_dict = {'start_date': 'min', '연간판매량': 'sum', '예상전수': 'sum'}
    if '투자분석명' in df_plan.columns: agg_dict['투자분석명'] = 'first'

    plan_agg = df_plan.groupby('공사관리번호').agg(agg_dict).reset_index()
    plan_agg.rename(columns={'예상전수': '계획전수', '연간판매량': '계획판매량'}, inplace=True)

    actual_merged = df_actual.merge(plan_agg[['공사관리번호', 'start_date']], on='공사관리번호', how='inner')
    valid_actuals = actual_merged[actual_merged['sale_date'] >= actual_merged['start_date']].copy()

    sales_agg = valid_actuals.groupby('공사관리번호')['사용량'].sum().reset_index().rename(columns={'사용량': '실적판매량'})
    house_agg = valid_actuals.sort_values('sale_date').groupby('공사관리번호').tail(1)[['공사관리번호', '전수']].rename(columns={'전수': '실적전수'})

    base = df_meta.merge(plan_agg, on='공사관리번호', how='inner')
    base = base.merge(sales_agg, on='공사관리번호', how='left')
    base = base.merge(house_agg, on='공사관리번호', how='left')

    base['실적판매량'] = base['실적판매량'].fillna(0)
    base['실적전수'] = base['실적전수'].fillna(0)

    # 달성률 계산
    if not valid_actuals.empty: max_date = valid_actuals['sale_date'].max()
    else: max_date = pd.Timestamp.now()
    
    def calc_months(start):
        if pd.isnull(start): return 0
        return max(0, (max_date.year - start.year) * 12 + (max_date.month - start.month) + 1)
    
    base['months'] = base['start_date'].apply(calc_months)
    base['누적계획판매량'] = (base['계획판매량'] / 12) * base['months']
    
    if '투자분석명' in base.columns:
        base['구간명'] = base['투자분석명'].fillna(base['공사명'])
    else:
        base['구간명'] = base['공사명']

    base['판매량달성률'] = np.where(base['누적계획판매량'] > 0, base['실적판매량'] / base['누적계획판매량'] * 100, 0)
    base['전수달성률'] = np.where(base['계획전수'] > 0, base['실적전수'] / base['계획전수'] * 100, 0)
    
    # ★ 수정: 분석시행번호 제거하고 필요한 컬럼만 선택
    target_cols = [
        '연도', '용도', '공사관리번호', '구간명', 
        '누적계획판매량', '실적판매량', '판매량달성률', 
        '계획전수', '실적전수', '전수달성률'
    ]
    return base[[c for c in target_cols if c in base.columns]]

df = load_data(FILE_PATH)

if df is None:
    st.stop()

# -----------------------------------------------------------------------------
# 3. 스타일링 및 표시
# -----------------------------------------------------------------------------

# (1) 색상 적용 함수
def color_highlight(val):
    if val >= 100:
        return 'color: blue; font-weight: bold;'
    elif val < 50:
        return 'color: red;'
    return ''

# (2) 포맷팅 (Pandas Styler)
styled_df = df.style.format({
    "누적계획판매량": "{:,.0f}",
    "실적판매량": "{:,.0f}",
    "계획전수": "{:,.0f}",
    "실적전수": "{:,.0f}",
    "판매량달성률": "{:,.1f}%",
    "전수달성률": "{:,.1f}%",
}).map(color_highlight, subset=['판매량달성률', '전수달성률'])

# (3) Streamlit Dataframe 출력
st.dataframe(
    styled_df,
    use_container_width=True,
    hide_index=True,
    height=800,
    column_config={
        "누적계획판매량": st.column_config.NumberColumn("누적계획(m³)", help="계획된 누적 판매량"),
        "실적판매량": st.column_config.NumberColumn("실적(m³)", help="실제 판매량"),
        "판매량달성률": st.column_config.NumberColumn("판매달성률", help="계획 대비 실적 비율"),
        "계획전수": st.column_config.NumberColumn("계획(전)"),
        "실적전수": st.column_config.NumberColumn("실적(전)"),
    }
)