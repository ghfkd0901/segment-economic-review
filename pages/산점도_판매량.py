import streamlit as st
import pandas as pd
import numpy as np
import plotly.express as px
import os

# -----------------------------------------------------------------------------
# 1. 페이지 설정
# -----------------------------------------------------------------------------
st.set_page_config(page_title="계획 vs 실적 산점도", layout="wide", page_icon="🎯")

st.title("🎯 [통합] 계획 vs 실적 비교 산점도")
st.markdown("""
**데이터 처리 및 시각화 방식:**
* **날짜 처리:** `20200630` → `2020-06-30`, `201901` → `2019-01-01`로 정밀 변환
* **유효 실적:** `매출일자` >= `공급예정일자`인 데이터만 실적으로 집계
* **데이터 테이블:** 천 단위 콤마(,)와 퍼센트(%) 서식을 적용하여 가독성 확보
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
# 2. 데이터 로드 및 날짜 정밀 변환
# -----------------------------------------------------------------------------
@st.cache_data
def load_data(file_path):
    if not os.path.exists(file_path):
        st.error(f"❌ 파일을 찾을 수 없습니다: {file_path}")
        return None, None, None

    try:
        df_final = pd.read_excel(file_path, sheet_name='최종리스트')
        df_plan = pd.read_excel(file_path, sheet_name='구간별계획판매량')
        df_actual = pd.read_excel(file_path, sheet_name='구간별실제판매량')
    except Exception as e:
        st.error(f"❌ 엑셀 로드 오류: {e}")
        return None, None, None

    # 1. 공사관리번호 문자열 변환 및 공백 제거
    for df in [df_final, df_plan, df_actual]:
        if '공사관리번호' in df.columns:
            df['공사관리번호'] = df['공사관리번호'].astype(str).str.strip()

    # 2. 공급예정일자 변환 (YYYYMMDD -> datetime)
    if '공급예정일자' in df_plan.columns:
        # 숫자로 들어올 수 있으니 문자로 강제 변환 후 공백/점 제거
        df_plan['date_str'] = df_plan['공급예정일자'].astype(str).str.strip().str.replace('.', '')
        df_plan['start_date'] = pd.to_datetime(df_plan['date_str'], format='%Y%m%d', errors='coerce')
    
    # 3. 매출년월 변환 (YYYYMM -> datetime)
    if '매출년월' in df_actual.columns:
        df_actual['date_str'] = df_actual['매출년월'].astype(str).str.strip().str.replace('.', '')
        # 해당 월의 1일로 설정됨
        df_actual['sale_date'] = pd.to_datetime(df_actual['date_str'], format='%Y%m', errors='coerce')

    return df_final, df_plan, df_actual

df_final, df_plan_raw, df_actual_raw = load_data(BASE_FILE_PATH)

if df_final is not None:
    # -----------------------------------------------------------------------------
    # 3. 사이드바 설정
    # -----------------------------------------------------------------------------
    st.sidebar.header("🎛️ 분석 옵션")
    
    analysis_mode = st.sidebar.radio(
        "분석 기준 선택",
        (
            "투자구간명 기준 (구간 단위)", 
            "분석시행번호 기준 (투자 단위)", 
            "공사관리번호 기준 (현장 단위)"
        ),
        index=0
    )
    
    st.sidebar.markdown("---")
    
    # 필터링
    all_usages = sorted(df_final['용도'].dropna().unique())
    sel_usages = st.sidebar.multiselect("용도 선택", all_usages, default=all_usages)

    all_years = sorted(df_final['연도'].dropna().unique())
    sel_years = st.sidebar.multiselect("투자 연도 선택", all_years, default=all_years)

    # -----------------------------------------------------------------------------
    # 4. 데이터 전처리: Merge 전 그룹화 + 날짜 필터링 (핵심 로직)
    # -----------------------------------------------------------------------------
    
    # (1) 계획 데이터 그룹화
    # 날짜 변환 실패(NaT)한 행은 제외
    df_plan_clean = df_plan_raw.dropna(subset=['start_date']).copy()
    
    # 공사번호별로 가장 빠른(min) 공급예정일과 연간판매량 합계(sum) 계산 -> 1:1 관계 형성
    df_plan_agg = df_plan_clean.groupby('공사관리번호').agg({
        'start_date': 'min',
        '연간판매량': 'sum'
    }).reset_index()

    # (2) 실적 데이터 필터링 (매출일 >= 계획일)
    df_actual_clean = df_actual_raw.dropna(subset=['sale_date']).copy()
    
    # 실적에 계획일자 정보를 붙임 (비교를 위해)
    df_actual_merged = df_actual_clean.merge(df_plan_agg[['공사관리번호', 'start_date']], on='공사관리번호', how='inner')
    
    # 통계용 카운트
    total_matches = len(df_actual_merged)
    
    # [필터] 공급예정일 이후의 매출만 유효 실적으로 인정
    valid_actuals = df_actual_merged[df_actual_merged['sale_date'] >= df_actual_merged['start_date']].copy()
    
    # 통계용 카운트
    valid_matches = len(valid_actuals)

    # (3) 유효 실적 그룹화 -> 1:1 관계 형성
    df_actual_agg = valid_actuals.groupby('공사관리번호')['사용량'].sum().reset_index()
    df_actual_agg.rename(columns={'사용량': '누적실적'}, inplace=True)

    # -----------------------------------------------------------------------------
    # 5. 메인 데이터 병합 및 계산
    # -----------------------------------------------------------------------------
    
    # 메타 데이터(최종리스트) 필터링
    filtered_meta = df_final[
        (df_final['용도'].isin(sel_usages)) & 
        (df_final['연도'].isin(sel_years))
    ].copy()

    # 병합: 메타 + 계획(Inner) + 실적(Left)
    base_df = filtered_meta.merge(df_plan_agg, on='공사관리번호', how='inner')
    base_df = base_df.merge(df_actual_agg, on='공사관리번호', how='left')
    
    # 실적이 없으면 0으로 채움
    base_df['누적실적'] = base_df['누적실적'].fillna(0)

    # 누적 계획 계산을 위한 경과 기간(월) 산출
    if not df_actual_clean.empty:
        global_max_date = df_actual_clean['sale_date'].max()
    else:
        global_max_date = pd.Timestamp.now()

    def calc_months(start_date):
        if pd.isnull(start_date): return 0
        # (현재년 - 시작년)*12 + (현재월 - 시작월) + 1
        return max(0, (global_max_date.year - start_date.year) * 12 + (global_max_date.month - start_date.month) + 1)

    base_df['months_passed'] = base_df['start_date'].apply(calc_months)
    base_df['누적계획'] = (base_df['연간판매량'] / 12) * base_df['months_passed']

    # -----------------------------------------------------------------------------
    # [안전 장치] 컬럼 매칭 및 결측치 처리 (KeyError 방지)
    # -----------------------------------------------------------------------------
    
    # 투자구간명이 없으면 투자분석명 -> 공사명 순으로 대체
    if '투자구간명' not in base_df.columns:
        base_df['투자구간명'] = base_df.get('투자분석명', base_df['공사명'])
            
    base_df['투자구간명'] = base_df['투자구간명'].fillna(base_df.get('투자분석명', base_df['공사명'])).fillna(base_df['공사명'])
    
    # 분석시행번호 기준 표시 이름 설정
    if '분석시행번호' in base_df.columns:
        base_df['분석시행_표시명'] = base_df.get('투자분석명', base_df['공사명'])
    else:
        base_df['분석시행번호'] = base_df['공사관리번호'] 
        base_df['분석시행_표시명'] = base_df['공사명']

    # -----------------------------------------------------------------------------
    # 6. 사용자 선택 기준에 따른 최종 집계 (Re-Aggregation)
    # -----------------------------------------------------------------------------
    if "투자구간명" in analysis_mode:
        final_df = base_df.groupby('투자구간명').agg({
            '용도': 'first',
            '구청': 'first',
            '연도': 'first',
            '누적계획': 'sum',
            '누적실적': 'sum'
        }).reset_index()
        final_df['표시이름'] = final_df['투자구간명']

    elif "분석시행번호" in analysis_mode:
        final_df = base_df.groupby('분석시행번호').agg({
            '분석시행_표시명': 'first',
            '용도': 'first',
            '구청': 'first',
            '연도': 'first',
            '누적계획': 'sum',
            '누적실적': 'sum'
        }).reset_index()
        final_df['표시이름'] = final_df['분석시행_표시명']

    else:
        final_df = base_df.copy()
        final_df['표시이름'] = final_df['공사명']

    # 달성률 계산
    final_df['달성률'] = np.where(final_df['누적계획'] > 0, (final_df['누적실적'] / final_df['누적계획']) * 100, 0)

    # -----------------------------------------------------------------------------
    # ★ [신규 요청] 상단 종합 현황 (KPI Cards)
    # -----------------------------------------------------------------------------
    if not final_df.empty:
        st.divider()
        st.subheader(f"📊 {analysis_mode.split(' ')[0]} 종합 현황")
        
        # 전체 통계 계산
        kpi_count = len(final_df)
        kpi_plan = final_df['누적계획'].sum()
        kpi_actual = final_df['누적실적'].sum()
        kpi_rate = (kpi_actual / kpi_plan * 100) if kpi_plan > 0 else 0

        # 카드 4개 배치
        k1, k2, k3, k4 = st.columns(4)
        k1.metric("총 구간 수", f"{kpi_count:,} 개")
        k2.metric("누적 계획 판매량", f"{kpi_plan:,.0f}")
        k3.metric("누적 실제 판매량", f"{kpi_actual:,.0f}", delta=f"{kpi_actual - kpi_plan:,.0f}")
        k4.metric("종합 달성률", f"{kpi_rate:.1f}%")
        st.divider()

        # -----------------------------------------------------------------------------
        # 7. 시각화 (Scatter Plot)
        # -----------------------------------------------------------------------------
        
        col_opt1, col_opt2 = st.columns([1, 4])
        use_log = col_opt1.checkbox("로그 스케일 적용", value=False)

        fig = px.scatter(
            final_df, 
            x='누적계획', 
            y='누적실적', 
            color='용도',
            hover_name='표시이름',        
            # 호버 툴팁 포맷 설정
            hover_data={'누적계획': ':,.0f', '누적실적': ':,.0f', '달성률': ':.1f%', '용도': True},
            log_x=use_log, 
            log_y=use_log,
            height=700,
            title=f"📈 계획 vs 실적 상관관계 분석"
        )

        fig.update_traces(marker=dict(size=10, line=dict(width=1, color='DarkSlateGrey')))

        # 1:1 기준선 (Red Dash Line)
        max_val = final_df[['누적계획', '누적실적']].max().max()
        start_val = 1 if use_log else 0
        
        fig.add_shape(
            type="line",
            x0=start_val, y0=start_val, 
            x1=max_val, y1=max_val,
            line=dict(color="Red", width=2, dash="dash"),
        )
        
        # [디자인] 로그 스케일 해제 시 0점 주변 여백(Padding) 추가하여 잘림 방지
        if not use_log:
            x_max = final_df['누적계획'].max()
            y_max = final_df['누적실적'].max()
            # 최대값의 3% 정도를 음수 영역으로 확보
            x_padding = x_max * 0.03
            y_padding = y_max * 0.03
            
            fig.update_xaxes(range=[-x_padding, x_max * 1.05])
            fig.update_yaxes(range=[-y_padding, y_max * 1.05])

        fig.update_layout(
            legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1)
        )

        st.plotly_chart(fig, use_container_width=True)
        
        # -------------------------------------------------------------------------
        # 8. 검증 데이터 및 상세 테이블 (Pandas Style 적용)
        # -------------------------------------------------------------------------
        st.divider()
        col_check1, col_check2 = st.columns(2)
        with col_check1:
            st.caption(f"ℹ️ 총 매칭된 실적 데이터: {total_matches:,} 건")
        with col_check2:
            st.caption(f"✅ 유효 실적 (계획일 이후): {valid_matches:,} 건")

        with st.expander(f"📋 {analysis_mode.split(' ')[0]} 데이터 상세 리스트", expanded=True):
            # 1. 보기 좋게 정렬
            display_df = final_df.sort_values(by='달성률', ascending=False)
            
            # 2. 보여줄 컬럼 선정
            cols_to_show = ['투자구간명', '용도', '구청', '연도', '누적계획', '누적실적', '달성률']
            if '투자구간명' not in display_df.columns:
                 cols_to_show = ['표시이름', '용도', '구청', '연도', '누적계획', '누적실적', '달성률']
            
            # 실제 존재하는 컬럼만 필터링
            final_cols = [c for c in cols_to_show if c in display_df.columns]

            # 3. [핵심] 스타일 서식 적용 (콤마 및 퍼센트)
            styled_df = display_df[final_cols].style.format({
                '누적계획': '{:,.1f}', 
                '누적실적': '{:,.1f}', 
                '달성률': '{:.1f}%'
            })

            st.dataframe(styled_df, use_container_width=True)

    else:
        st.warning("선택한 조건에 해당하는 데이터가 없습니다.")