import html
import re
import streamlit as st
from template_engine import ExcelTemplateEngine, DEFAULT_TEMPLATE_INPUTS


st.set_page_config(
    page_title="정밀 사업수지 시뮬레이션 | Excel Template Injection",
    page_icon="🏢",
    layout="wide",
)

# 네이비/다크 B2B 커스텀 스타일 + 예쁜 보고서 표 CSS
st.markdown(
    """
    <style>
    .stApp {
        background-color: #0B1120;
        color: #F1F5F9;
    }
    section[data-testid="stSidebar"] {
        background-color: #0F172A;
        border-right: 1px solid #1E293B;
    }
    .hero-box {
        background: linear-gradient(135deg, #0F172A 0%, #1E3A8A 100%);
        border: 1px solid #3B82F6;
        border-radius: 12px;
        padding: 20px 24px;
        margin-bottom: 18px;
    }
    .hero-title {
        font-size: 1.55rem;
        font-weight: 700;
        color: #FFFFFF;
        margin-bottom: 6px;
    }
    .hero-sub {
        font-size: 0.92rem;
        color: #CBD5E1;
    }
    div[data-testid="stDownloadButton"] > button {
        height: 56px;
        font-size: 1.08rem;
        font-weight: 700;
        border-radius: 10px;
        background: linear-gradient(90deg, #2563EB 0%, #1D4ED8 100%);
        color: #FFFFFF;
        border: 1px solid #60A5FA;
    }
    div[data-testid="stDownloadButton"] > button:hover {
        background: linear-gradient(90deg, #3B82F6 0%, #2563EB 100%);
        border-color: #93C5FD;
    }

    /* 예쁜 엑셀 보고서 테이블 스타일 */
    .excel-table-wrap {
        max-height: 600px;
        overflow-x: auto;
        overflow-y: auto;
        border: 1px solid #1E293B;
        border-radius: 10px;
        background-color: #0F172A;
        box-shadow: 0 4px 20px rgba(0, 0, 0, 0.35);
    }
    .excel-table {
        width: max-content;
        min-width: 100%;
        border-collapse: separate;
        border-spacing: 0;
        font-size: 0.85rem;
        line-height: 1.45;
        font-variant-numeric: tabular-nums;
    }
    .excel-table td {
        padding: 7px 12px;
        border-bottom: 1px solid #1E293B;
        border-right: 1px solid #162032;
        white-space: nowrap;
        color: #E2E8F0;
        background-color: #0F172A;
    }
    .excel-table tr:hover td {
        background-color: #1A2942 !important;
    }
    .excel-table td.num {
        text-align: right;
        font-family: "Consolas", "Pretendard", monospace;
        color: #F8FAFC;
    }
    .excel-table td.txt {
        text-align: left;
    }
    /* 가장 왼쪽 열 틀고정 (스크롤 시 고정) */
    .excel-table td.sticky-col-1 {
        position: sticky;
        left: 0;
        z-index: 3;
        box-shadow: 2px 0 6px rgba(0, 0, 0, 0.35);
    }
    .excel-table td.sticky-col-1-narrow {
        position: sticky;
        left: 0;
        min-width: 52px;
        max-width: 52px;
        width: 52px;
        text-align: center;
        z-index: 3;
    }
    .excel-table td.sticky-col-2 {
        position: sticky;
        left: 52px;
        z-index: 3;
        box-shadow: 2px 0 6px rgba(0, 0, 0, 0.4);
    }
    /* 배너(제목/부제목) 행: 전체 열 병합 + 왼쪽 여백 깔끔 */
    .excel-table td.banner-cell {
        text-align: left;
        white-space: nowrap;
        overflow: visible;
    }
    /* 행 유형별 하이라이트 */
    .excel-table tr.row-title td {
        background: #1E3A8A;
        color: #FFFFFF;
        font-weight: 700;
        font-size: 0.94rem;
        border-bottom: 2px solid #3B82F6;
    }
    .excel-table tr.row-subtitle td {
        background: #131F38;
        color: #CBD5E1;
        font-size: 0.82rem;
        border-bottom: 1px solid #334155;
    }
    .excel-table tr.row-header td {
        background-color: #1E293B;
        color: #93C5FD;
        font-weight: 700;
        text-align: center;
        border-bottom: 2px solid #334155;
    }
    .excel-table tr.row-section td {
        background-color: #172554;
        color: #60A5FA;
        font-weight: 700;
    }
    .excel-table tr.row-subtotal td {
        background-color: #162033;
        color: #FDE68A;
        font-weight: 700;
        border-top: 1px solid #334155;
        border-bottom: 1px solid #334155;
    }
    .excel-table tr.row-highlight td {
        background-color: #1E293B;
        color: #34D399;
        font-weight: 700;
    }
    .excel-table td.rowspan-center {
        vertical-align: middle !important;
        text-align: center !important;
        font-weight: 700;
        color: #93C5FD !important;
        background-color: #131F38 !important;
        border-right: 1px solid #334155;
    }
    .excel-table td.cell-danger {
        background-color: #5C1919 !important;
        color: #FCA5A5 !important;
        font-weight: 700;
        border: 1px solid #EF4444;
    }
    </style>
    """,
    unsafe_allow_html=True,
)


_NUM_PATTERN = re.compile(r'^-?[\d,]+(?:\.\d+)?%?$')


def render_pretty_excel_table(sheet_info, sheet_name=""):
    """원본 엑셀의 실제 가로/세로 병합(colspan/rowspan)을 보존한 예쁜 보고서 HTML 표 렌더링"""
    rows = sheet_info['rows']
    merges = sheet_info['merges']
    skip = sheet_info['skip']
    num_cols = sheet_info['num_cols']
    if not rows or num_cols == 0:
        st.info("표시할 데이터가 없습니다.")
        return

    is_cf_sheet = "03_사업수지" in sheet_name
    last_col_idx = num_cols - 1
    rows_html = []

    for r_idx, cells in enumerate(rows):
        non_empty = [(i, c.strip()) for i, c in enumerate(cells) if c.strip()]
        joined = " ".join(c for _, c in non_empty)

        # 행 성격 판별
        row_cls = ""
        if "■" in joined:
            row_cls = "row-title"
        elif r_idx == 1 and len(non_empty) == 1:
            row_cls = "row-subtitle"
        elif any(k in joined for k in ["★", "세전 당기순이익", "총 사업비 합계", "총 분양매출 합계"]):
            row_cls = "row-highlight"
        elif any(k in joined for k in ["소계", "합계"]):
            row_cls = "row-subtotal"
        elif any(joined.strip().startswith(p) for p in ["Ⅰ.", "Ⅱ.", "Ⅲ.", "Ⅳ.", "Ⅴ.", "Ⅵ.", "1. ", "2. ", "3. ", "4. ", "5. ", "6. ", "7. "]):
            row_cls = "row-section"
        elif any(k in [c.strip() for c in cells] for k in ["항목", "구분", "세부 비목 및 항목명", "비목 구분", "타입", "공기"]):
            row_cls = "row-header"

        # 1개 셀에만 텍스트가 있는 제목·부제목·섹션 배너 행은 병합이 없더라도 전체 colspan
        has_rowspan_in_row = any((r_idx, cc) in skip or merges.get((r_idx, cc), (1, 1))[0] > 1 for cc in range(num_cols))
        is_single_banner = (
            not has_rowspan_in_row
            and len(non_empty) == 1
            and num_cols > 1
            and (row_cls in ("row-title", "row-subtitle", "row-section") or r_idx <= 1)
        )
        if is_single_banner:
            banner_txt = html.escape(non_empty[0][1])
            rows_html.append(
                f'<tr class="{row_cls}">'
                f'<td colspan="{num_cols}" class="banner-cell">{banner_txt}</td>'
                f'</tr>'
            )
            continue

        is_deficit_row = "재원 과부족" in joined
        tds = []
        c_idx = 0
        while c_idx < num_cols:
            if (r_idx, c_idx) in skip:
                c_idx += 1
                continue

            rs, cs = merges.get((r_idx, c_idx), (1, 1))
            val = cells[c_idx]
            stripped = val.strip()

            # 병합이 없지만 '■' 섹션 제목 뒤에 빈 셀이 연속되면 오른쪽 빈 셀까지 자연스럽게 colspan 확장
            if rs == 1 and cs == 1 and stripped.startswith("■"):
                extra_c = c_idx + 1
                while extra_c < num_cols and not cells[extra_c].strip() and (r_idx, extra_c) not in skip and (r_idx, extra_c) not in merges:
                    extra_c += 1
                cs = extra_c - c_idx

            escaped = html.escape(val).replace("\n", "<br>")
            is_num = bool(stripped and _NUM_PATTERN.match(stripped))
            is_formula_err = any(tok in stripped for tok in ('#REF!', '#DIV/0!', '#VALUE!', '#NAME?', '#N/A', '#NUM!'))
            is_neg_deficit = is_deficit_row and is_num and stripped.startswith('-')
            is_consistency_nonzero = (
                is_cf_sheet and c_idx == last_col_idx and row_cls != "row-header"
                and is_num and stripped.replace(',', '').rstrip('%') not in ('0', '0.00', '-0', '-0.00')
            )

            cls_list = ["num" if is_num else "txt"]
            if rs > 1:
                cls_list.append("rowspan-center")

            # 왼쪽 열 틀고정 (가로 병합이 없는 일반 데이터 열에만 적용해 레이아웃 깨짐 방지)
            if cs == 1:
                if is_cf_sheet:
                    if c_idx == 0:
                        cls_list.append("sticky-col-1-narrow")
                    elif c_idx == 1:
                        cls_list.append("sticky-col-2")
                else:
                    if c_idx == 0:
                        cls_list.append("sticky-col-1")

            if is_formula_err or is_neg_deficit or is_consistency_nonzero:
                cls_list.append("cell-danger")

            span_attrs = ""
            if rs > 1:
                span_attrs += f' rowspan="{rs}"'
            if cs > 1:
                span_attrs += f' colspan="{cs}"'

            tds.append(f'<td{span_attrs} class="{" ".join(cls_list)}">{escaped}</td>')
            c_idx += cs

        rows_html.append(f'<tr class="{row_cls}">{"".join(tds)}</tr>')

    table_html = (
        '<div class="excel-table-wrap">'
        '<table class="excel-table">'
        f'<tbody>{"".join(rows_html)}</tbody>'
        '</table>'
        '</div>'
    )
    st.markdown(table_html, unsafe_allow_html=True)


def get_engine():
    return ExcelTemplateEngine("부동산개발_사업성분석_보고서.xlsx")


@st.cache_data
def load_preview_data(_version="v5_new_base"):
    return get_engine().get_preview_sheets_with_merges()


engine = get_engine()

# 세션 상태 초기화 (설계개요 업로드 시 위젯 값 자동 갱신용)
for k, v in DEFAULT_TEMPLATE_INPUTS.items():
    wk = f"w_{k}"
    if wk not in st.session_state:
        st.session_state[wk] = v

if 'last_uploaded_sig' not in st.session_state:
    st.session_state['last_uploaded_sig'] = None
if 'upload_logs' not in st.session_state:
    st.session_state['upload_logs'] = []


# ---------------------------------------------------------
# 1. 사이드바: 설계개요 입력 방식 선택 (파일 업로드 OR 개략 자동 생성)
# ---------------------------------------------------------
with st.sidebar:
    st.markdown("## 📂 설계개요 입력 / 자동 생성")
    design_mode = st.radio(
        "입력 방식 선택",
        ["📁 설계개요 파일 업로드", "✨ 설계개요 없음 (개략 자동 생성)"],
        horizontal=False,
        label_visibility="collapsed",
    )

    if design_mode == "📁 설계개요 파일 업로드":
        uploaded_file = st.file_uploader(
            "설계개요 파일 업로드 (.xlsx, .csv, .pdf)",
            type=["xlsx", "csv", "pdf"],
            help="설계개요 파일을 올리면 대지면적·건폐율·용적률·연면적·층수 등을 자동 추출해 즉시 계산합니다.",
        )

        if uploaded_file is not None:
            sig = f"{uploaded_file.name}_{uploaded_file.size}"
            if st.session_state['last_uploaded_sig'] != sig:
                extracted, logs = ExcelTemplateEngine.parse_design_overview(uploaded_file)
                st.session_state['last_uploaded_sig'] = sig
                if extracted:
                    for key, val in extracted.items():
                        st.session_state[f"w_{key}"] = val
                    st.session_state['upload_logs'] = logs
                    st.rerun()
                else:
                    st.session_state['upload_logs'] = ["추출 가능한 건축개요 수치를 찾지 못했습니다. 아래에서 직접 입력해 주세요."]
    else:
        st.caption("토지면적·용적률·상품비율만 넣으면 울산 달동 및 주상복합 실무 기준으로 건축개요·세대수·층수·공기를 자동 생성합니다.")
        unit_choice = st.radio("토지 면적 단위", ["평", "㎡"], horizontal=True)
        if unit_choice == "평":
            rough_land_input = st.number_input("토지 면적 (평)", min_value=100.0, value=1200.0, step=50.0)
            rough_land_m2 = rough_land_input * 3.305785
        else:
            rough_land_m2 = st.number_input("토지 면적 (㎡)", min_value=300.0, value=3960.5, step=100.0)

        rough_far = st.number_input("목표 용적률 (%)", min_value=150.0, max_value=1200.0, value=750.0, step=10.0)
        rc1, rc2, rc3 = st.columns(3)
        with rc1:
            r_apt = st.number_input("APT(%)", min_value=0, max_value=100, value=73, step=1)
        with rc2:
            r_ot = st.number_input("OT(%)", min_value=0, max_value=100, value=21, step=1)
        with rc3:
            r_ret = st.number_input("상가(%)", min_value=0, max_value=100, value=6, step=1)

        if r_apt + r_ot + r_ret != 100:
            st.warning(f"비율 합계: {r_apt + r_ot + r_ret}% (적용 시 100%로 자동 보정)")

        if st.button("🚀 개략 설계개요 자동 생성 & 적용", type="primary", use_container_width=True):
            gen_inputs, gen_logs = ExcelTemplateEngine.generate_rough_design(
                land_area_m2=rough_land_m2,
                far_pct=rough_far,
                ratio_apt_pct=r_apt,
                ratio_ot_pct=r_ot,
                ratio_retail_pct=r_ret,
            )
            for key, val in gen_inputs.items():
                st.session_state[f"w_{key}"] = val
            st.session_state['upload_logs'] = gen_logs
            st.rerun()

    if st.session_state['upload_logs']:
        with st.expander("✅ 적용된 설계개요 요약", expanded=True):
            for msg in st.session_state['upload_logs']:
                st.caption(f"• {msg}")

    if st.button("🔄 기본값(울산 달동)으로 초기화", use_container_width=True):
        for k, v in DEFAULT_TEMPLATE_INPUTS.items():
            st.session_state[f"w_{k}"] = v
        st.session_state['last_uploaded_sig'] = None
        st.session_state['upload_logs'] = []
        st.rerun()

    st.divider()
    st.markdown("## ⚙️ 사업수지 변수 입력")

    with st.expander("1️⃣ 대지 및 건축개요", expanded=True):
        st.number_input("공부상 대지면적 (㎡)", min_value=100.0, step=10.0, key="w_land_area_m2")
        st.number_input("제척 면적 (㎡)", min_value=0.0, step=10.0, key="w_deduct_area_m2")
        st.number_input("계획 건폐율 (%)", min_value=10.0, max_value=90.0, step=0.5, format="%.2f", key="w_coverage_ratio_pct")
        st.number_input("계획 용적률 (%)", min_value=100.0, max_value=1500.0, step=5.0, format="%.2f", key="w_far_pct")
        st.number_input("지상 연면적 (㎡)", min_value=100.0, step=100.0, key="w_gfa_above_m2")
        st.number_input("지하 연면적 (㎡)", min_value=0.0, step=100.0, key="w_gfa_below_m2")

    with st.expander("🗓️ 건축 규모 · 사업기간 · 중도금 일정 (자동연동)", expanded=True):
        st.number_input("지하 층수 (층당 2.0개월)", min_value=1, max_value=10, step=1, key="w_floors_below")
        st.number_input("지상 층수 (층당 0.5개월)", min_value=3, max_value=70, step=1, key="w_floors_above")
        st.number_input("착공 전 인허가/토지기간 (개월)", min_value=6, max_value=24, step=1, key="w_pre_months")
        st.number_input("준공 후 정산기간 (개월)", min_value=1, max_value=6, step=1, key="w_settle_months")
        st.selectbox("중도금 분할 횟수 (회)", [4, 5, 6], key="w_mid_payment_count")

    with st.expander("2️⃣ 상품별 평당 분양가", expanded=True):
        st.number_input("아파트 평당 분양가 (천원)", min_value=5000, step=500, key="w_price_apt_py_k")
        st.number_input("오피스텔 평당 분양가 (천원)", min_value=3000, step=500, key="w_price_ot_py_k")
        st.number_input("상가 평당 분양가 (천원)", min_value=5000, step=500, key="w_price_retail_py_k")

    with st.expander("3️⃣ 주요 사업비 및 용역비", expanded=True):
        st.number_input("토지매입비 (억원)", min_value=1.0, step=10.0, key="w_land_purchase_eok")
        st.number_input("토지 취득세율 (%)", min_value=0.0, max_value=15.0, step=0.1, format="%.2f", key="w_land_tax_pct")
        st.number_input("직접 도급공사비 (천원/평)", min_value=3000, step=100, key="w_const_cost_py_k")
        st.number_input("건축 설계비 (천원/평)", min_value=0, step=10, key="w_design_cost_py_k")
        st.number_input("공사 감리비 (천원/평)", min_value=0, step=10, key="w_supervision_cost_py_k")
        st.number_input("인허가 용역비 (억원)", min_value=0.0, step=0.5, key="w_permit_service_eok")
        st.number_input("광고홍보비율 (매출액 대비 %)", min_value=0.0, max_value=5.0, step=0.1, format="%.2f", key="w_ad_ratio_pct")
        st.number_input("분양대행수수료 (세대당 천원)", min_value=0, step=500, key="w_sales_fee_unit_k")
        st.number_input("신탁사 보수 (억원)", min_value=0.0, step=1.0, key="w_trust_fee_eok")
        st.number_input("사업 예비비 (억원)", min_value=0.0, step=1.0, key="w_contingency_eok")

    with st.expander("4️⃣ 본 PF (선·중·후순위) 및 중도금 조건", expanded=True):
        st.caption("기표: 후순위→중순위→선순위 | 추가인출·중간상환: 선순위 | 만기상환: 선→중→후")
        c_s1, c_s2 = st.columns(2)
        with c_s1:
            st.number_input("선순위 한도 (억)", min_value=0.0, step=10.0, key="w_pf_senior_eok")
        with c_s2:
            st.number_input("선순위 금리 (%)", min_value=0.0, max_value=20.0, step=0.25, format="%.2f", key="w_pf_senior_rate_pct")

        c_m1, c_m2 = st.columns(2)
        with c_m1:
            st.number_input("중순위 한도 (억)", min_value=0.0, step=10.0, key="w_pf_mezz_eok")
        with c_m2:
            st.number_input("중순위 금리 (%)", min_value=0.0, max_value=25.0, step=0.25, format="%.2f", key="w_pf_mezz_rate_pct")

        c_j1, c_j2 = st.columns(2)
        with c_j1:
            st.number_input("후순위 한도 (억)", min_value=0.0, step=10.0, key="w_pf_junior_eok")
        with c_j2:
            st.number_input("후순위 금리 (%)", min_value=0.0, max_value=30.0, step=0.25, format="%.2f", key="w_pf_junior_rate_pct")

        total_pf_eok = st.session_state["w_pf_senior_eok"] + st.session_state["w_pf_mezz_eok"] + st.session_state["w_pf_junior_eok"]
        st.caption(f"💡 총 본 PF 약정한도 합계: **{total_pf_eok:,.1f} 억원**")

        st.number_input("최초 기표 금액 (억, 0=자동)", min_value=0.0, step=10.0, key="w_pf_init_draw_eok")
        st.number_input("본 PF 금융수수료율 (%)", min_value=0.0, max_value=5.0, step=0.1, format="%.2f", key="w_pf_fee_pct")
        st.selectbox(
            "💳 중도금 대출 방식",
            options=["자납", "이자후불제", "무이자"],
            format_func=lambda x: {"자납": "자납 (중도금 대출 없음)", "이자후불제": "중도금 이자후불 (선납 후 잔금 시 회수)", "무이자": "중도금 무이자 (사업자 전액 부담)"}[x],
            key="w_mid_interest_type",
        )
        st.number_input("중도금 대출 비율 (%)", min_value=0.0, max_value=80.0, step=5.0, key="w_mid_loan_ratio_pct")
        st.number_input("중도금 대출 금리 (연 %)", min_value=1.0, max_value=12.0, step=0.25, format="%.2f", key="w_mid_loan_rate_pct")


user_inputs = {k: st.session_state[f"w_{k}"] for k in DEFAULT_TEMPLATE_INPUTS}


# ---------------------------------------------------------
# 2. 메인 화면 상단: 헤더 & 중도금 방식 선택 & 대형 다운로드 버튼 & 실시간 KPI
# ---------------------------------------------------------
st.markdown(
    """
    <div class="hero-box">
        <div class="hero-title">🏢 정밀 사업수지 시뮬레이션 (Excel Template Injection)</div>
        <div class="hero-sub">설계개요 파일을 올리거나 왼쪽 변수를 수정하면 즉시 요약 지표를 계산하고, 수식·서식이 100% 보존된 완성본 엑셀을 다운로드할 수 있습니다.</div>
    </div>
    """,
    unsafe_allow_html=True,
)

# 엑셀 바이너리 생성 & 실시간 KPI 계산
report_bytes = engine.generate_report(user_inputs)
realtime_kpis, _ = engine.calculate_realtime_summary(user_inputs)

dl_col1, dl_col2 = st.columns([2.2, 1.8])
with dl_col1:
    st.download_button(
        label="📥 완성된 보고서 다운로드 (Excel - 수식·서식 100% 보존)",
        data=report_bytes,
        file_name="완성본_부동산개발_사업성분석_보고서.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
    )
with dl_col2:
    sch = realtime_kpis['schedule']
    mid_str = ", ".join(f"M{m:02d}" for m in sch['mid_months'])
    st.info(
        f"📐 **면적**: 대지 `{realtime_kpis['실사용대지_평']:,.2f} 평` · 연면적 `{realtime_kpis['총연면적_평']:,.2f} 평`\n\n"
        f"🗓️ **자동 일정 ({sch['total_months']}개월)**: 본공사 `{sch['const_months']}개월` (착공 `M{sch['start_m']:02d}` → 준공/잔금 `M{sch['completion_m']:02d}`) · "
        f"중도금({sch['mid_count']}회): `{mid_str}`"
    )

st.markdown("##### 📊 실시간 사업수지 시뮬레이션 KPI (입력값 연동)")
k1, k2, k3, k4 = st.columns(4)
k1.metric("총 분양매출 (A)", f"{realtime_kpis['총분양매출_억']:,.2f} 억원")
k2.metric("총 순사업비 (B)", f"{realtime_kpis['총순사업비_억']:,.2f} 억원")
profit_val = realtime_kpis['세전당기순이익_억']
k3.metric(
    "세전 당기순이익",
    f"{profit_val:,.2f} 억원",
    delta="흑자" if profit_val >= 0 else "적자",
    delta_color="normal" if profit_val >= 0 else "inverse",
)
k4.metric("손익분기 분양률 (BEP)", f"{realtime_kpis['손익분기분양률_pct']:.2f} %")

# 정합성검증 및 재원 과부족 경보 시스템
validation = engine.validate_feasibility(user_inputs)
if validation['errors'] or validation['warnings']:
    for err in validation['errors']:
        st.error(f"🚨 **[경고] {err}**")
    for warn in validation['warnings']:
        st.warning(f"⚠️ **[주의] {warn}**")
else:
    st.success(
        f"✅ **정합성 검증 통과 · 재원 과부족 이상 없음** "
        f"(추정 최소 가용재원: `+{validation['est_net_cash_eok']:,.2f} 억원`)"
    )

st.divider()


# ---------------------------------------------------------
# 3. 메인 화면 하단: 원본 엑셀 시트 미리보기 (예쁜 보고서 표)
# ---------------------------------------------------------
st.markdown("### 📑 엑셀 보고서 시트 미리보기")
st.caption("상하·좌우 스크롤을 통해 전체 시트 내용을 보고서 양식 그대로 확인하실 수 있습니다.")

sheets_data = load_preview_data()
sheet_names = list(sheets_data.keys())
tabs = st.tabs([f"📄 {name}" for name in sheet_names])

for tab, name in zip(tabs, sheet_names):
    with tab:
        sheet_info = sheets_data[name]
        st.caption(f"시트명: `{name}` · 총 {len(sheet_info['rows'])}행 × {sheet_info['num_cols']}열")
        render_pretty_excel_table(sheet_info, sheet_name=name)
