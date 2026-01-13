import streamlit as st
import pandas as pd
import numpy as np
import os

# -----------------------------------------------------------------------------
# 1. 페이지 설정
# -----------------------------------------------------------------------------
st.set_page_config(page_title="경제성 분석 집계표", layout="wide", page_icon="📈")

st.title("📈 경제성 분석 종합 집계표")
st.markdown("""
**집계 기준:**
* **총구간수:** 해당 조건에 포함된 공사 관리번호의 개수
* **계획판매량:** 공사 기간 경과분을 반영한 **누적 계획** (연간계획 ÷ 12 × 경과월수)
* **실적판매량:** 공급예정일 이후 발생한 **유효 실적 합계**
* **전수(가구수):** 계획은 `예상전수` 합계, 실적은 `현재전수(최신 스냅샷)` 합계
""")
st.divider()

# -----------------------------------------------------------------------------
# [경로 설정] 상대 경로로 변경 (어디서 실행하든 동작하도록)
# -----------------------------------------------------------------------------
# 1. 현재 이 파일의 위치(pages 폴더)를 찾음
current_dir = os.path.dirname(os.path.abspath(__file__))

# 2. 한 단계 위(프로젝트 루트)로 올라감
project_root = os.path.dirname(current_dir)

# 3. data 폴더 안의 엑셀 파일 경로 생성
FILE_PATH = os.path.join(project_root, "data", "20260113-구간별사후경제성검토_전산자료요청양식.xlsx")

# (디버깅용 - 경로 확인 필요시 주석 해제)
# st.write(f"📂 데이터 경로: {FILE_PATH}")


# -----------------------------------------------------------------------------
# 2. 데이터 로드 및 전처리 (검증된 로직)
# -----------------------------------------------------------------------------
@st.cache_data
def load_and_process_data(file_path):
    if not os.path.exists(file_path):
        st.error(f"❌ 파일을 찾을 수 없습니다: {file_path}")
        return None

    try:
        df_meta = pd.read_excel(file_path, sheet_name='최종리스트')
        df_plan = pd.read_excel(file_path, sheet_name='구간별계획판매량')
        df_actual = pd.read_excel(file_path, sheet_name='구간별실제판매량')
    except Exception as e:
        st.error(f"❌ 엑셀 로드 오류: {e}")
        return None

    # 컬럼 정리
    for df in [df_meta, df_plan, df_actual]:
        if '공사관리번호' in df.columns:
            df['공사관리번호'] = df['공사관리번호'].astype(str).str.strip()
        df.columns = [str(c).strip() for c in df.columns]

    # 날짜 변환
    if '공급예정일자' in df_plan.columns:
        df_plan['date_str'] = df_plan['공급예정일자'].astype(str).str.strip().str.replace('.', '')
        df_plan['start_date'] = pd.to_datetime(df_plan['date_str'], format='%Y%m%d', errors='coerce')
    
    if '매출년월' in df_actual.columns:
        df_actual['date_str'] = df_actual['매출년월'].astype(str).str.strip().str.replace('.', '')
        df_actual['sale_date'] = pd.to_datetime(df_actual['date_str'], format='%Y%m', errors='coerce')

    # [1] 계획 데이터 집계
    plan_agg = df_plan.groupby('공사관리번호').agg({
        'start_date': 'min',
        '연간판매량': 'sum',
        '예상전수': 'sum'
    }).reset_index().rename(columns={'예상전수': '계획전수'})

    # [2] 실적 데이터 집계 (유효성 검증)
    actual_merged = df_actual.merge(plan_agg[['공사관리번호', 'start_date']], on='공사관리번호', how='inner')
    valid_actuals = actual_merged[actual_merged['sale_date'] >= actual_merged['start_date']].copy()

    # 판매량 (Sum)
    sales_agg = valid_actuals.groupby('공사관리번호')['사용량'].sum().reset_index().rename(columns={'사용량': '실적판매량'})
    
    # 전수 (Snapshot)
    house_agg = valid_actuals.sort_values('sale_date').groupby('공사관리번호').tail(1)[['공사관리번호', '전수']].rename(columns={'전수': '실적전수'})

    # [3] 병합
    base = df_meta.merge(plan_agg, on='공사관리번호', how='inner')
    base = base.merge(sales_agg, on='공사관리번호', how='left')
    base = base.merge(house_agg, on='공사관리번호', how='left')

    base['실적판매량'] = base['실적판매량'].fillna(0)
    base['실적전수'] = base['실적전수'].fillna(0)

    # [4] 누적 계획 계산 (Achievement Rate 분모용)
    if not valid_actuals.empty: max_date = valid_actuals['sale_date'].max()
    else: max_date = pd.Timestamp.now()
    
    def calc_months(start):
        if pd.isnull(start): return 0
        return max(0, (max_date.year - start.year) * 12 + (max_date.month - start.month) + 1)
    
    base['months'] = base['start_date'].apply(calc_months)
    base['계획판매량'] = (base['연간판매량'] / 12) * base['months']

    return base

df = load_and_process_data(FILE_PATH)

if df is None:
    st.stop()

# -----------------------------------------------------------------------------
# 3. 집계 함수 정의 (총구간수 추가됨)
# -----------------------------------------------------------------------------
def create_summary_table(df, group_cols):
    # 1. 그룹핑 및 합계 계산 (공사관리번호 count 추가)
    summary = df.groupby(group_cols).agg({
        '공사관리번호': 'count',  # 구간 수 카운트
        '계획판매량': 'sum',
        '실적판매량': 'sum',
        '계획전수': 'sum',
        '실적전수': 'sum'
    }).reset_index()
    
    # 컬럼명 변경
    summary.rename(columns={'공사관리번호': '총구간수'}, inplace=True)
    
    # 2. 달성률 계산
    summary['판매량달성률'] = np.where(summary['계획판매량'] > 0, summary['실적판매량'] / summary['계획판매량'] * 100, 0)
    summary['전수달성률'] = np.where(summary['계획전수'] > 0, summary['실적전수'] / summary['계획전수'] * 100, 0)
    
    # 3. 컬럼 순서 정리 (총구간수를 맨 앞으로)
    cols = group_cols + ['총구간수', '계획판매량', '실적판매량', '판매량달성률', '계획전수', '실적전수', '전수달성률']
    return summary[cols]

def style_dataframe(df):
    return df.style.format({
        '총구간수': '{:,.0f} 개',  # 개수 포맷
        '계획판매량': '{:,.0f}',
        '실적판매량': '{:,.0f}',
        '판매량달성률': '{:.1f}%',
        '계획전수': '{:,.0f}',
        '실적전수': '{:,.0f}',
        '전수달성률': '{:.1f}%'
    }).background_gradient(
        subset=['판매량달성률', '전수달성률'], 
        cmap="RdYlGn", vmin=0, vmax=120
    )

# -----------------------------------------------------------------------------
# 4. 화면 구성 (Vertical Layout)
# -----------------------------------------------------------------------------

# Table 1: 연도별
st.subheader("① 연도별 집계")
df_year = create_summary_table(df, ['연도'])
st.dataframe(style_dataframe(df_year), use_container_width=True)
st.divider()

# Table 2: 용도별
st.subheader("② 용도별 집계")
df_usage = create_summary_table(df, ['용도'])
st.dataframe(style_dataframe(df_usage), use_container_width=True)
st.divider()

# Table 3: 연도 > 용도
st.subheader("③ 연도 > 용도별 집계")
df_year_usage = create_summary_table(df, ['연도', '용도'])
st.dataframe(style_dataframe(df_year_usage), use_container_width=True)
st.divider()

# Table 4: 용도 > 연도
st.subheader("④ 용도 > 연도별 집계")
df_usage_year = create_summary_table(df, ['용도', '연도'])
st.dataframe(style_dataframe(df_usage_year), use_container_width=True)

# -----------------------------------------------------------------------------
# 5. 마무리
# -----------------------------------------------------------------------------
st.divider()
st.caption("📥 데이터를 엑셀로 다운로드하려면 각 표 오른쪽 위의 다운로드 아이콘을 사용하세요.")