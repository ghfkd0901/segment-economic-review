import streamlit as st
import pandas as pd
import numpy as np
import plotly.express as px
import os

# -----------------------------------------------------------------------------
# 1. 페이지 설정
# -----------------------------------------------------------------------------
st.set_page_config(page_title="계획 vs 실적(전수) 산점도", layout="wide", page_icon="🏠")

st.title("🏠 [통합] 계획 vs 실적 '전수(가구수)' 비교")
st.markdown("""
**데이터 처리 방식 (전수 기준):**
* **계획 데이터:** `예상전수` (목표 가구 수)
* **실적 데이터:** `전수` (중복 합산이 아닌, **가장 최근 매출년월의 스냅샷** 사용)
* **테이블 서식:** 가구 수는 천 단위 콤마(,)만, 달성률은 퍼센트(%)로 표시
""")

# -----------------------------------------------------------------------------
# [경로 설정] 상대 경로로 변경 (어디서 실행하든 동작하도록)
# -----------------------------------------------------------------------------
# 현재 파일(산점도_전수.py)의 위치: .../구간별경제성사후검토/pages
current_dir = os.path.dirname(os.path.abspath(__file__))

# 프로젝트 루트(한 단계 위): .../구간별경제성사후검토
project_root = os.path.dirname(current_dir)

# 데이터 파일 경로 결합
BASE_FILE_PATH = os.path.join(project_root, "data", "20260113-구간별사후경제성검토_전산자료요청양식.xlsx")

# (디버깅용 - 경로 확인 후 주석 처리 가능)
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

    # 2. 공급예정일자 변환
    if '공급예정일자' in df_plan.columns:
        df_plan['date_str'] = df_plan['공급예정일자'].astype(str).str.strip().str.replace('.', '')
        df_plan['start_date'] = pd.to_datetime(df_plan['date_str'], format='%Y%m%d', errors='coerce')
    
    # 3. 매출년월 변환
    if '매출년월' in df_actual.columns:
        df_actual['date_str'] = df_actual['매출년월'].astype(str).str.strip().str.replace('.', '')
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
    # 4. 데이터 전처리: 핵심 수정 부분 (전수 로직 적용)
    # -----------------------------------------------------------------------------
    
    # (1) 계획 데이터 그룹화 (예상 전수 합계)
    df_plan_clean = df_plan_raw.dropna(subset=['start_date']).copy()
    df_plan_agg = df_plan_clean.groupby('공사관리번호').agg({
        'start_date': 'min',
        '예상전수': 'sum'  # 전수 비교를 위해 컬럼 변경
    }).reset_index()

    # (2) 실적 데이터 필터링 및 스냅샷 추출
    df_actual_clean = df_actual_raw.dropna(subset=['sale_date']).copy()
    
    # 계획일 이후 데이터만 필터링
    df_actual_merged = df_actual_clean.merge(df_plan_agg[['공사관리번호', 'start_date']], on='공사관리번호', how='inner')
    valid_actuals = df_actual_merged[df_actual_merged['sale_date'] >= df_actual_merged['start_date']].copy()
    
    # [핵심] 공사관리번호별로 '가장 최근 날짜'의 행만 남김 (스냅샷)
    valid_actuals_snapshot = valid_actuals.sort_values('sale_date').groupby('공사관리번호').tail(1)
    
    # (3) 유효 실적 그룹화
    df_actual_agg = valid_actuals_snapshot[['공사관리번호', '전수']].copy()
    df_actual_agg.rename(columns={'전수': '현재전수'}, inplace=True)

    # -----------------------------------------------------------------------------
    # 5. 메인 데이터 병합 및 계산
    # -----------------------------------------------------------------------------
    
    filtered_meta = df_final[
        (df_final['용도'].isin(sel_usages)) & 
        (df_final['연도'].isin(sel_years))
    ].copy()

    # 병합
    base_df = filtered_meta.merge(df_plan_agg, on='공사관리번호', how='inner')
    base_df = base_df.merge(df_actual_agg, on='공사관리번호', how='left')
    
    base_df['현재전수'] = base_df['현재전수'].fillna(0)
    base_df['계획전수'] = base_df['예상전수'] 

    # 컬럼 안전 처리
    if '투자구간명' not in base_df.columns:
        base_df['투자구간명'] = base_df.get('투자분석명', base_df['공사명'])
            
    base_df['투자구간명'] = base_df['투자구간명'].fillna(base_df.get('투자분석명', base_df['공사명'])).fillna(base_df['공사명'])
    
    if '분석시행번호' in base_df.columns:
        base_df['분석시행_표시명'] = base_df.get('투자분석명', base_df['공사명'])
    else:
        base_df['분석시행번호'] = base_df['공사관리번호'] 
        base_df['분석시행_표시명'] = base_df['공사명']

    # -----------------------------------------------------------------------------
    # 6. 사용자 선택 기준에 따른 최종 집계
    # -----------------------------------------------------------------------------
    if "투자구간명" in analysis_mode:
        final_df = base_df.groupby('투자구간명').agg({
            '용도': 'first',
            '구청': 'first',
            '연도': 'first',
            '계획전수': 'sum',
            '현재전수': 'sum'
        }).reset_index()
        final_df['표시이름'] = final_df['투자구간명']

    elif "분석시행번호" in analysis_mode:
        final_df = base_df.groupby('분석시행번호').agg({
            '분석시행_표시명': 'first',
            '용도': 'first',
            '구청': 'first',
            '연도': 'first',
            '계획전수': 'sum',
            '현재전수': 'sum'
        }).reset_index()
        final_df['표시이름'] = final_df['분석시행_표시명']

    else:
        final_df = base_df.copy()
        final_df['표시이름'] = final_df['공사명']

    # 달성률 계산
    final_df['달성률'] = np.where(final_df['계획전수'] > 0, (final_df['현재전수'] / final_df['계획전수']) * 100, 0)

    # -----------------------------------------------------------------------------
    # ★ 상단 종합 현황 (KPI Cards for Households)
    # -----------------------------------------------------------------------------
    if not final_df.empty:
        st.divider()
        st.subheader(f"📊 {analysis_mode.split(' ')[0]} 종합 현황 (가구수)")
        
        # 전체 통계 계산
        kpi_count = len(final_df)
        kpi_plan = final_df['계획전수'].sum()
        kpi_actual = final_df['현재전수'].sum()
        kpi_rate = (kpi_actual / kpi_plan * 100) if kpi_plan > 0 else 0

        # 카드 4개 배치
        k1, k2, k3, k4 = st.columns(4)
        k1.metric("총 구간 수", f"{kpi_count:,} 개")
        k2.metric("계획 전수 (가구)", f"{kpi_plan:,.0f}")
        k3.metric("현재 전수 (가구)", f"{kpi_actual:,.0f}", delta=f"{kpi_actual - kpi_plan:,.0f}")
        k4.metric("종합 달성률", f"{kpi_rate:.1f}%")
        
        st.divider()

        # -----------------------------------------------------------------------------
        # 7. 시각화
        # -----------------------------------------------------------------------------
        col_opt1, col_opt2 = st.columns([1, 4])
        use_log = col_opt1.checkbox("로그 스케일 적용", value=False)

        fig = px.scatter(
            final_df, 
            x='계획전수', 
            y='현재전수', 
            color='용도',
            hover_name='표시이름',        
            hover_data={'계획전수': ':,.0f', '현재전수': ':,.0f', '달성률': ':.1f%', '용도': True},
            log_x=use_log, 
            log_y=use_log,
            height=700,
            title=f"📈 계획 전수 vs 현재 전수(Snapshot) 상관관계"
        )

        fig.update_traces(marker=dict(size=10, line=dict(width=1, color='DarkSlateGrey')))

        # 1:1 기준선
        max_val = final_df[['계획전수', '현재전수']].max().max()
        start_val = 1 if use_log else 0
        
        fig.add_shape(
            type="line",
            x0=start_val, y0=start_val, 
            x1=max_val, y1=max_val,
            line=dict(color="Red", width=2, dash="dash"),
        )
        
        # 로그 스케일 해제 시 여백 확보
        if not use_log:
            x_max = final_df['계획전수'].max()
            y_max = final_df['현재전수'].max()
            x_padding = x_max * 0.03
            y_padding = y_max * 0.03
            fig.update_xaxes(range=[-x_padding, x_max * 1.05])
            fig.update_yaxes(range=[-y_padding, y_max * 1.05])

        fig.update_layout(
            legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1)
        )

        st.plotly_chart(fig, use_container_width=True)
        
        # -------------------------------------------------------------------------
        # 8. 검증 데이터 확인 (스타일 적용 완료!)
        # -------------------------------------------------------------------------
        with st.expander(f"📋 {analysis_mode.split(' ')[0]} 데이터 상세 리스트", expanded=True):
            # 1. 보기 좋게 정렬
            display_df = final_df.sort_values(by='달성률', ascending=False)
            
            # 2. 보여줄 컬럼 선정
            cols_to_show = ['투자구간명', '용도', '구청', '연도', '계획전수', '현재전수', '달성률']
            if '투자구간명' not in display_df.columns:
                 cols_to_show = ['표시이름', '용도', '구청', '연도', '계획전수', '현재전수', '달성률']
            
            final_cols = [c for c in cols_to_show if c in display_df.columns]

            # 3. [핵심] 스타일 적용
            # {:,.0f} : 가구수는 정수로 표시 (예: 1,500)
            # {:.1f}% : 달성률은 소수점 1자리 + % (예: 95.5%)
            styled_df = display_df[final_cols].style.format({
                '계획전수': '{:,.0f}', 
                '현재전수': '{:,.0f}', 
                '달성률': '{:.1f}%'
            })

            st.dataframe(styled_df, use_container_width=True)

    else:
        st.warning("선택한 조건에 해당하는 데이터가 없습니다.")