import copy
import io
import math
import re
import openpyxl
from openpyxl.utils import get_column_letter
import pandas as pd
import pdfplumber


# 원본 엑셀(울산 남구 달동 1247-3) 기준 기본 입력값
DEFAULT_TEMPLATE_INPUTS = {
    # 1) 대지 및 건축개요 (02_건축개요및면적표)
    'land_area_m2': 3960.50,        # 공부상 대지면적 (㎡)
    'deduct_area_m2': 0.0,          # 제척 면적 (㎡)
    'coverage_ratio_pct': 47.776,   # 계획 건폐율 (%)
    'far_pct': 749.943,             # 계획 용적률 (%)
    'gfa_above_m2': 29701.50,       # 지상 연면적 (㎡)
    'gfa_below_m2': 12990.77,       # 지하 연면적 (㎡)
    # 1-2) 건축 규모 및 사업기간 (설계개요 연동)
    'floors_below': 4,              # 지하 층수 (층당 2.0개월)
    'floors_above': 36,             # 지상 층수 (층당 0.5개월)
    'pre_months': 10,               # 착공 전 인허가/토지기간 (개월)
    'settle_months': 1,             # 준공 후 정산기간 (개월)
    'mid_payment_count': 6,         # 중도금 분할 횟수 (회)
    'mid_interest_type': '이자후불제',  # 중도금 이자지원 방식
    # 1-3) 세대수 및 상가 면적 (02_건축개요및면적표 D21:D24, F25, G25 연동)
    'apt_84a_units': 120,           # 아파트 84A 세대수
    'apt_84b_units': 69,            # 아파트 84B 세대수
    'ot_84a_units': 26,             # 오피스텔 84OA 실수
    'ot_84b_units': 26,             # 오피스텔 84OB 실수
    'retail_excl_py': 374.34,       # 상가 전용면적 (평)
    'retail_sales_py': 499.13,      # 상가 분양면적 (평)
    'parking_total': 354,           # 계획 총 주차대수 (대)
    # 2) 상품별 평당 분양가 (천원/평)
    'price_apt_py_k': 24500,        # 아파트 평당 분양가 (천원)
    'price_ot_py_k': 15000,         # 오피스텔 평당 분양가 (천원)
    'price_retail_py_k': 22500,     # 상가 평당 분양가 (천원)
    # 3) 주요 사업비 입력 (천원 / 비율)
    'land_purchase_eok': 330.0,     # 토지매입비 (억원 -> 천원 변환 주입)
    'land_tax_pct': 4.6,            # 토지 취득세율 (%)
    'const_cost_py_k': 8000,        # 직접 도급공사비 (천원/평)
    'design_cost_py_k': 110,        # 건축 설계비 (천원/평)
    'supervision_cost_py_k': 200,   # 공사 감리비 (천원/평)
    'permit_service_eok': 9.0,      # 인허가 용역비 (억원)
    'ad_ratio_pct': 0.8,            # 광고홍보비율 (매출액 대비 %)
    'sales_fee_unit_k': 10000,      # 분양대행수수료 (세대당 천원)
    'trust_fee_eok': 10.0,          # 신탁사 보수 (억원)
    'contingency_eok': 20.0,        # 사업 예비비 (억원)
    # 4) 금융 및 중도금 조건 (선순위/중순위/후순위 PF 트렌치)
    'pf_senior_eok': 900.0,         # 선순위 PF 한도 (억원)
    'pf_senior_rate_pct': 5.0,      # 선순위 PF 금리 (연 %)
    'pf_mezz_eok': 250.0,           # 중순위 PF 한도 (억원)
    'pf_mezz_rate_pct': 7.0,        # 중순위 PF 금리 (연 %)
    'pf_junior_eok': 140.0,         # 후순위 PF 한도 (억원)
    'pf_junior_rate_pct': 9.5,      # 후순위 PF 금리 (연 %)
    'pf_init_draw_eok': 450.0,      # 최초 기표 금액 (억원, 0 입력 시 당월 필요자금 자동 기표)
    'pf_fee_pct': 1.2,              # 본 PF 금융수수료율 (%)
    'mid_loan_ratio_pct': 60.0,     # 중도금 대출 비율 (%)
    'mid_loan_rate_pct': 4.5,       # 중도금 대출 금리 (연 %)
}


class ExcelTemplateEngine:
    def __init__(self, template_path="부동산개발_사업성분석_보고서.xlsx"):
        self.template_path = template_path

    @staticmethod
    def generate_rough_design(land_area_m2, far_pct, ratio_apt_pct=73.0, ratio_ot_pct=21.0, ratio_retail_pct=6.0):
        """
        설계개요가 없을 때 토지면적(㎡), 용적률(%), 아파트·오피스텔·상가 비율(%)만으로
        울산 달동 레퍼런스 및 국내 주상복합 실무 기준에 맞춘 개략 설계개요를 자동 생성
        """
        land_m2 = max(100.0, float(land_area_m2))
        far = max(100.0, float(far_pct))

        # 비율 정규화 (합계 100%)
        r_sum = max(1e-6, float(ratio_apt_pct) + float(ratio_ot_pct) + float(ratio_retail_pct))
        r_apt = float(ratio_apt_pct) / r_sum
        r_ot = float(ratio_ot_pct) / r_sum
        r_ret = float(ratio_retail_pct) / r_sum

        # 1) 건폐율 & 지상 연면적 (주상복합 상업지역 실무 기준 건폐율 48.0%)
        coverage_pct = 48.0
        gfa_above_m2 = round(land_m2 * (far / 100.0), 2)
        gfa_above_py = gfa_above_m2 / 3.305785

        # 2) 상품별 세대수·면적 산출 (울산 달동 84㎡ 국민평형 + 주상복합 전용률 기준)
        # 아파트: 전용률 74.1% (전용 25.71평 / 공급 34.71평)
        apt_units = max(0, int(round((gfa_above_py * r_apt) / 34.71)))
        apt_84a = int(round(apt_units * 0.635))
        apt_84b = max(0, apt_units - apt_84a)

        # 오피스텔: 전용률 51.8% (전용 25.71평 / 지상공급 34.71평 / 계약 49.67평)
        ot_units = max(0, int(round((gfa_above_py * r_ot) / 34.71)))
        ot_84a = ot_units // 2
        ot_84b = ot_units - ot_84a

        # 상가: 분양면적 = 지상연면적 × 상가비율, 전용률 60.0% (실무 50~65% 안전 기준)
        retail_sales_py = round(gfa_above_py * r_ret, 2)
        retail_excl_py = round(retail_sales_py * 0.60, 2)

        # 3) 법정·실무 주차대수 (아파트 1.4대/세대, 오피스텔 1.4대/실, 상가 110㎡당 1대)
        park_apt = int(round(apt_units * 1.40))
        park_ot = int(round(ot_units * 1.40))
        park_ret = int(round((retail_sales_py * 3.305785) / 110.0))
        parking_total = max(10, park_apt + park_ot + park_ret)

        # 4) 지하 연면적 (지상 대비 43.7% vs 주차대수 × 36.7㎡/대 중 큰 값 적용)
        gfa_below_m2 = round(max(gfa_above_m2 * 0.437, parking_total * 36.7), 2)

        # 5) 지하·지상 층수 자동 산정
        # 지하: 1개층 바닥면적 ≈ 대지 × 0.82 (흙막이 이격 고려)
        floors_below = max(1, min(8, int(math.ceil(gfa_below_m2 / (land_m2 * 0.82)))))
        # 지상: 주상복합 타워부 기준층 효율 ≈ 대지 × 0.208 (울산 달동 실측)
        floors_above = max(5, min(60, int(round(gfa_above_m2 / (land_m2 * 0.208)))))

        generated = {
            'land_area_m2': round(land_m2, 2),
            'deduct_area_m2': 0.0,
            'coverage_ratio_pct': coverage_pct,
            'far_pct': round(far, 2),
            'gfa_above_m2': gfa_above_m2,
            'gfa_below_m2': gfa_below_m2,
            'floors_below': floors_below,
            'floors_above': floors_above,
            'apt_84a_units': apt_84a,
            'apt_84b_units': apt_84b,
            'ot_84a_units': ot_84a,
            'ot_84b_units': ot_84b,
            'retail_excl_py': retail_excl_py,
            'retail_sales_py': retail_sales_py,
            'parking_total': parking_total,
        }
        sch = ExcelTemplateEngine.compute_schedule(generated)
        summary_logs = [
            f"대지 {land_m2:,.1f}㎡ ({land_m2/3.305785:,.1f}평) · 용적률 {far:.1f}% · 건폐율 {coverage_pct:.1f}%",
            f"지상 {gfa_above_m2:,.1f}㎡ / 지하 {gfa_below_m2:,.1f}㎡ (지하/지상 {gfa_below_m2/gfa_above_m2*100:.1f}%)",
            f"규모: 지하 {floors_below}층 ~ 지상 {floors_above}층 (본공사 {sch['const_months']}개월, 총 {sch['total_months']}개월)",
            f"세대/실: 아파트 {apt_units}세대(84A {apt_84a}·84B {apt_84b}) + 오피스텔 {ot_units}실 + 상가 {retail_sales_py:,.1f}평",
            f"예상 주차대수: 총 {parking_total:,}대 (APT {park_apt} · OT {park_ot} · 상가 {park_ret})",
        ]
        return generated, summary_logs

    @staticmethod
    def compute_schedule(user_inputs=None):
        """
        설계개요(지하/지상 층수, 착공 전/정산 기간)를 바탕으로
        적정 본공사 공기, 전체 사업기간, 본PF 기표월, 실착공월, 중도금 1~N차 월, 준공월 자동 산출
        """
        inputs = {**DEFAULT_TEMPLATE_INPUTS, **(user_inputs or {})}
        floors_below = max(1, int(inputs['floors_below']))
        floors_above = max(1, int(inputs['floors_above']))
        pre_months = max(6, min(24, int(inputs['pre_months'])))
        settle_months = max(1, min(6, int(inputs['settle_months'])))
        mid_count = max(3, min(6, int(inputs.get('mid_payment_count', 6))))

        # 02_건축개요및면적표 F31~F35 공식과 동일 (엑셀 ROUND와 동일한 사사오입 적용)
        raw_const = floors_below * 2.0 + floors_above * 0.5 + 3.0 + 7.0
        const_months = max(12, min(50, int(math.floor(raw_const + 0.5))))
        total_months = pre_months + const_months + settle_months

        pf_m = max(4, pre_months - 1)          # 본PF 기표월 (착공 2개월 전, 기본 M09)
        start_m = pre_months + 1               # 실착공/분양개시월 (기본 M11)
        completion_m = pre_months + const_months  # 준공/입주잔금/PF완제월 (기본 M46)

        # 중도금 납부월 자동 배분: 착공 이후 ~ 준공 전월 사이 균등 분할
        mid_months = []
        used = set()
        for k in range(1, mid_count + 1):
            m = start_m + round(const_months * k / (mid_count + 1))
            m = max(start_m + 1, min(completion_m - 1, m))
            while m in used and m < completion_m - 1:
                m += 1
            while m in used and m > start_m + 1:
                m -= 1
            used.add(m)
            mid_months.append(m)
        mid_months.sort()

        return {
            'floors_below': floors_below,
            'floors_above': floors_above,
            'pre_months': pre_months,
            'const_months': const_months,
            'settle_months': settle_months,
            'total_months': total_months,
            'pf_m': pf_m,
            'start_m': start_m,
            'completion_m': completion_m,
            'mid_months': mid_months,
            'mid_count': len(mid_months),
        }

    def get_sheet_names(self):
        wb = openpyxl.load_workbook(self.template_path, read_only=True)
        names = wb.sheetnames
        wb.close()
        return names

    @staticmethod
    def _copy_cell_style(src_cell, dst_cell):
        if src_cell.has_style:
            dst_cell.font = copy.copy(src_cell.font)
            dst_cell.fill = copy.copy(src_cell.fill)
            dst_cell.border = copy.copy(src_cell.border)
            dst_cell.alignment = copy.copy(src_cell.alignment)
            dst_cell.number_format = src_cell.number_format

    def _rebuild_cashflow_sheet(self, wb, inputs, sch):
        """
        03_사업수지및CashFlow_통합 시트의 월별 열(M01~M{total_months}),
        중도금/잔금 시기, 표준공정율, PF 이자/인출/상환, 집행 합계, 정합성 검증 열을
        설계개요 기반 사업기간에 맞춰 동적으로 재구축
        """
        ws = wb['03_사업수지및CashFlow_통합']
        max_row = ws.max_row

        T = sch['total_months']
        pre_m = sch['pre_months']
        const_m = sch['const_months']
        pf_m = sch['pf_m']
        start_m = sch['start_m']
        comp_m = sch['completion_m']
        mid_months = sch['mid_months']
        mid_count = sch['mid_count']
        mid_share_each = round(0.60 / mid_count, 6)

        first_col = 9                 # I열 = M01
        last_m_col = first_col + T - 1
        sum_col = last_m_col + 1      # 집행 합계 열
        chk_col = last_m_col + 2      # 정합성 검증 열

        def m_col(m_num):
            return first_col + m_num - 1

        def m_let(m_num):
            return get_column_letter(m_col(m_num))

        first_L = get_column_letter(first_col)
        last_m_L = get_column_letter(last_m_col)
        sum_L = get_column_letter(sum_col)
        pf_L = m_let(pf_m)
        pre_pf_L = m_let(pf_m - 1)
        start_L = m_let(start_m)
        comp_L = m_let(comp_m)
        pre_comp_L = m_let(comp_m - 1)

        # 원본 스타일 백업 (20열=일반월, 56열=집행합계, 57열=정합성검증)
        orig_month_styles = {}
        orig_sum_styles = {}
        orig_chk_styles = {}
        for r in range(1, max_row + 1):
            orig_month_styles[r] = copy.copy(ws.cell(r, 20))
            orig_sum_styles[r] = copy.copy(ws.cell(r, 56))
            orig_chk_styles[r] = copy.copy(ws.cell(r, 57))

        # 열 수 변경 시 상단/섹션 병합 셀 범위 정리
        for m_range in list(ws.merged_cells.ranges):
            if m_range.max_col > chk_col:
                min_r, min_c, max_r = m_range.min_row, m_range.min_col, m_range.max_row
                ws.unmerge_cells(str(m_range))
                if min_c < chk_col:
                    ws.merge_cells(start_row=min_r, start_column=min_c, end_row=max_r, end_column=chk_col)

        # 열 수 축소 시 잉여 열 제거
        if ws.max_column > chk_col:
            ws.delete_cols(chk_col + 1, ws.max_column - chk_col)

        # 열 너비 및 기본 스타일 세팅
        for c in range(first_col, last_m_col + 1):
            ws.column_dimensions[get_column_letter(c)].width = 13.0
        ws.column_dimensions[sum_L].width = 16.0
        ws.column_dimensions[get_column_letter(chk_col)].width = 15.0

        for r in range(5, max_row + 1):
            for c in range(first_col, last_m_col + 1):
                self._copy_cell_style(orig_month_styles[r], ws.cell(r, c))
            self._copy_cell_style(orig_sum_styles[r], ws.cell(r, sum_col))
            self._copy_cell_style(orig_chk_styles[r], ws.cell(r, chk_col))

        # 1) 상단 안내문구 동기화 (R3)
        mid_str = ",".join(f"M{m:02d}" for m in mid_months)
        ws['B3'] = (
            f"사업기간: M01~M{T:02d} (착공 전 {pre_m}개월 + 본공사 {const_m}개월 + 정산 {sch['settle_months']}개월) "
            f"| 중도금({mid_count}회): {mid_str} | 준공/잔금: M{comp_m:02d}"
        )

        # 2) R5 헤더 & R6 마일스톤
        milestones = {
            1: "수의계약/계약금10%",
            3: "토지잔금90%/인허가착수",
            4: "건축/경관심의",
            max(5, pre_m - 2): "사업계획승인",
            pf_m: "본PF기표",
            max(pf_m + 1, start_m - 1): "HUG보증/M·H건립",
            start_m: "실착공/분양개시",
            comp_m: "준공/PF완제",
            T: "사업정산/Exit",
        }
        for idx, mm in enumerate(mid_months, start=1):
            milestones[mm] = f"중도금 {idx}차"

        for m in range(1, T + 1):
            c = m_col(m)
            ws.cell(5, c, f"M{m:02d}")
            ws.cell(6, c, milestones.get(m, "-"))
        ws.cell(5, sum_col, "집행 합계")
        ws.cell(6, sum_col, "-")
        ws.cell(5, chk_col, "정합성 검증")
        ws.cell(6, chk_col, "-")

        # 3) R7 본공사 표준공정율 (표준공정율 시트 Row = 5 + const_m, D열=4부터 참조)
        prog_row = 5 + const_m
        for m in range(1, T + 1):
            c = m_col(m)
            if start_m <= m < comp_m:
                offset = m - start_m  # 0 .. const_m - 2
                p_col_let = get_column_letter(4 + offset)
                ws.cell(7, c, f"=표준공정율!{p_col_let}{prog_row}")
            elif m == comp_m:
                ws.cell(7, c, f"=1-SUM({start_L}7:{pre_comp_L}7)")
            else:
                ws.cell(7, c, 0)

        # 4) R8~R13 분양률 (착공월부터 12개월간 배분, 공기가 짧으면 공기 내 압축)
        base_sales_curve = [0.30, 0.20, 0.10, 0.05, 0.05, 0.05, 0.05, 0.05, 0.05, 0.05, 0.02, 0.03]
        sales_span = min(len(base_sales_curve), max(1, comp_m - start_m))
        sales_curve = base_sales_curve[:sales_span]
        if sales_span < len(base_sales_curve):
            sales_curve[-1] = round(1.0 - sum(sales_curve[:-1]), 4)
        sales_end_m = start_m + sales_span - 1

        for m in range(1, T + 1):
            c = m_col(m)
            L = get_column_letter(c)
            pL = get_column_letter(c - 1) if m > 1 else None
            rate = sales_curve[m - start_m] if start_m <= m <= sales_end_m else 0
            for r_m, r_cum in ((8, 9), (10, 11), (12, 13)):
                ws.cell(r_m, c, rate)
                ws.cell(r_cum, c, f"={L}{r_m}" if m == 1 else f"={pL}{r_cum}+{L}{r_m}")

        # 5) R15~R25 수입 부문 (계약금 10% + 중도금 60% 자동배치 + 잔금 30% 준공월 정산)
        sales_end_L = m_let(sales_end_m)
        pre_sales_end_L = m_let(sales_end_m - 1) if sales_end_m > start_m else None
        mid_set = set(mid_months)

        for m in range(1, T + 1):
            c = m_col(m)
            L = get_column_letter(c)

            for r_tot, r_dep, r_mid, r_rate, r_cum in (
                (15, 16, 17, 8, 9),
                (18, 19, 20, 10, 11),
                (21, 22, 23, 12, 13),
            ):
                # 계약금 (10%): 마지막 분양월에 오차 보정
                if start_m <= m < sales_end_m:
                    ws.cell(r_dep, c, f"=ROUND($F${r_tot}*0.1*{L}{r_rate}, 0)")
                elif m == sales_end_m:
                    if pre_sales_end_L:
                        ws.cell(r_dep, c, f"=$F${r_dep}-SUM({start_L}{r_dep}:{pre_sales_end_L}{r_dep})")
                    else:
                        ws.cell(r_dep, c, f"=$F${r_dep}")
                else:
                    ws.cell(r_dep, c, 0)

                # 중도금(60%) 및 잔금(30%)
                if m in mid_set:
                    ws.cell(r_mid, c, f"=ROUND($F${r_tot}*{mid_share_each}*{L}{r_cum}, 0)")
                elif m == comp_m:
                    ws.cell(r_mid, c, f"=$F${r_mid}-SUM({first_L}{r_mid}:{pre_comp_L}{r_mid})")
                else:
                    ws.cell(r_mid, c, 0)

                # 소계
                ws.cell(r_tot, c, f"={L}{r_dep}+{L}{r_mid}")

            # R24 에쿼티 (M01 투입)
            ws.cell(24, c, "=$F$24" if m == 1 else 0)
            # R25 수입 부문 소계
            ws.cell(25, c, f"={L}15+{L}18+{L}21+{L}24")

        # 6) R28~R76 지출 부문 (7대 비목)
        # 보유세 납부월: 착공 후 12개월 간격 (최소 1회, 최대 4회)
        prop_months = [m for m in range(start_m + 5, comp_m, 12)]
        if not prop_months:
            prop_months = [max(start_m, comp_m - 1)]
        trust_months = max(1, comp_m - pf_m + 1)
        mh_rent_end = min(comp_m, pf_m + 11)
        mh_rent_span = mh_rent_end - pf_m + 1
        mh_op_end = min(comp_m, start_m + 11)
        mh_op_span = mh_op_end - start_m + 1
        ad_start = max(1, start_m - 1)
        ad_end = min(comp_m, ad_start + 4)
        agency_start = min(comp_m, start_m + 1)
        agency_end = min(comp_m, sales_end_m + 1)

        # 설계비 5단계 분할 시점
        design_m1, design_m2, design_m3, design_m4, design_m5 = (
            1,
            min(4, pf_m - 2),
            max(5, pf_m - 1),
            start_m,
            comp_m,
        )
        # 인허가 용역비 3단계
        perm_m1, perm_m2, perm_m3 = 3, max(4, min(5, pf_m - 1)), pf_m

        for m in range(1, T + 1):
            c = m_col(m)
            L = get_column_letter(c)

            # 1. 토지비 (R28~R32)
            ws.cell(28, c, "=ROUND($F$28*0.1, 0)" if m == 1 else (f"=$F$28-{first_L}28" if m == 3 else 0))
            ws.cell(29, c, "=$F$29" if m == 3 else 0)
            ws.cell(30, c, "=$F$30" if m == 3 else 0)
            ws.cell(31, c, "=$F$31" if m == 3 else 0)
            ws.cell(32, c, f"=SUM({L}28:{L}31)")

            # 2. 공사비 및 용역비 (R34~R43)
            if start_m <= m < comp_m:
                ws.cell(34, c, f"=ROUND($F$34*{L}7, 0)")
                ws.cell(40, c, f"=ROUND($F$40/{const_m}, 0)")
            elif m == comp_m:
                ws.cell(34, c, f"=$F$34-SUM({start_L}34:{pre_comp_L}34)")
                ws.cell(40, c, f"=$F$40-SUM({start_L}40:{pre_comp_L}40)")
            else:
                ws.cell(34, c, 0)
                ws.cell(40, c, 0)

            ws.cell(35, c, 0)  # 철거비
            ws.cell(36, c, "=$F$36" if m == comp_m - 1 else 0)
            ws.cell(37, c, "=$F$37" if m == comp_m - 1 else 0)
            ws.cell(38, c, "=$F$38" if m == comp_m - 1 else 0)

            if m == design_m1:
                ws.cell(39, c, "=ROUND($F$39*0.1, 0)")
            elif m == design_m2:
                ws.cell(39, c, "=ROUND($F$39*0.2, 0)")
            elif m == design_m3:
                ws.cell(39, c, "=ROUND($F$39*0.3, 0)")
            elif m == design_m4:
                ws.cell(39, c, "=ROUND($F$39*0.2, 0)")
            elif m == design_m5:
                ws.cell(39, c, f"=$F$39-{m_let(design_m1)}39-{m_let(design_m2)}39-{m_let(design_m3)}39-{m_let(design_m4)}39")
            else:
                ws.cell(39, c, 0)

            ws.cell(41, c, 0)  # 지구단위계획 (통합)
            if m == perm_m1:
                ws.cell(42, c, "=ROUND($F$42*0.2, 0)")
            elif m == perm_m2:
                ws.cell(42, c, "=ROUND($F$42*0.3, 0)")
            elif m == perm_m3:
                ws.cell(42, c, f"=$F$42-{m_let(perm_m1)}42-{m_let(perm_m2)}42")
            else:
                ws.cell(42, c, 0)
            ws.cell(43, c, f"=SUM({L}34:{L}42)")

            # 3. 판매비 및 마케팅 (R45~R51)
            if pf_m <= m < mh_rent_end:
                ws.cell(45, c, f"=ROUND($F$45/{mh_rent_span}, 0)")
            elif m == mh_rent_end:
                ws.cell(45, c, f"=$F$45-SUM({pf_L}45:{m_let(mh_rent_end - 1)}45)" if mh_rent_span > 1 else "=$F$45")
            else:
                ws.cell(45, c, 0)

            if m == pf_m:
                ws.cell(46, c, "=ROUND($F$46*0.5, 0)")
            elif m == pf_m + 1:
                ws.cell(46, c, f"=$F$46-{pf_L}46")
            else:
                ws.cell(46, c, 0)

            if start_m <= m < mh_op_end:
                ws.cell(47, c, f"=ROUND($F$47/{mh_op_span}, 0)")
            elif m == mh_op_end:
                ws.cell(47, c, f"=$F$47-SUM({start_L}47:{m_let(mh_op_end - 1)}47)" if mh_op_span > 1 else "=$F$47")
            else:
                ws.cell(47, c, 0)

            ws.cell(48, c, "=$F$48" if m == start_m - 1 else 0)

            if m == ad_start:
                ws.cell(49, c, "=ROUND($F$49*0.5, 0)")
            elif ad_start < m < ad_end:
                ws.cell(49, c, "=ROUND($F$49*0.125, 0)")
            elif m == ad_end:
                ws.cell(49, c, f"=$F$49-SUM({m_let(ad_start)}49:{m_let(ad_end - 1)}49)")
            else:
                ws.cell(49, c, 0)

            if agency_start <= m < agency_end:
                prev_m_L = m_let(m - 1)
                ws.cell(50, c, f"=ROUND($F$50*{prev_m_L}8, 0)")
            elif m == agency_end:
                ws.cell(50, c, f"=$F$50-SUM({m_let(agency_start)}50:{m_let(agency_end - 1)}50)" if agency_end > agency_start else "=$F$50")
            else:
                ws.cell(50, c, 0)
            ws.cell(51, c, f"=SUM({L}45:{L}50)")

            # 4. 부대비용 및 일반관리비 (R53~R58)
            ws.cell(53, c, 0)
            ws.cell(54, c, "=ROUND($F$54/2, 0)" if m == pf_m else (f"=$F$54-{pf_L}54" if m == pf_m + 1 else 0))
            ws.cell(55, c, 20000 if m < pf_m else 30000)
            ws.cell(56, c, 0)
            if pf_m <= m < comp_m:
                ws.cell(57, c, f"=ROUND($F$57/{trust_months}, 0)")
            elif m == comp_m:
                ws.cell(57, c, f"=$F$57-SUM({pf_L}57:{pre_comp_L}57)")
            else:
                ws.cell(57, c, 0)
            ws.cell(58, c, f"=SUM({L}53:{L}57)")

            # 5. 제세공과금 (R60~R67)
            ws.cell(60, c, "=$F$60" if m == comp_m else 0)
            if m in prop_months:
                if m == prop_months[-1]:
                    if len(prop_months) == 1:
                        ws.cell(61, c, "=$F$61")
                    else:
                        prev_terms = "-".join(f"{m_let(pm)}61" for pm in prop_months[:-1])
                        ws.cell(61, c, f"=$F$61-{prev_terms}")
                else:
                    ws.cell(61, c, f"=ROUND($F$61/{len(prop_months)}, 0)")
            else:
                ws.cell(61, c, 0)

            if agency_start <= m < agency_end:
                prev_m_L = m_let(m - 1)
                ws.cell(62, c, f"=ROUND($F$62*{prev_m_L}8, 0)")
            elif m == agency_end:
                ws.cell(62, c, f"=$F$62-SUM({m_let(agency_start)}62:{m_let(agency_end - 1)}62)" if agency_end > agency_start else "=$F$62")
            else:
                ws.cell(62, c, 0)

            ws.cell(63, c, "=$F$63" if m == start_m else 0)
            ws.cell(64, c, "=$F$64" if m == start_m else 0)
            ws.cell(65, c, "=$F$65" if m == comp_m else 0)
            ws.cell(66, c, "=$F$66" if m == comp_m else 0)
            ws.cell(67, c, f"=SUM({L}60:{L}66)")

            # 6. 금융비용 (R69~R73)
            ws.cell(69, c, "=$F$69" if m == pf_m else 0)
            ws.cell(70, c, "=$F$70" if m == pf_m else 0)
            ws.cell(71, c, f"={L}83")
            ws.cell(72, c, f"={L}103+{L}104")
            ws.cell(73, c, f"=SUM({L}69:{L}72)")

            # 7. 예비비 (R75~R76)
            if start_m <= m < comp_m:
                ws.cell(75, c, f"=ROUND($F$75/{const_m}, 0)")
            elif m == comp_m:
                ws.cell(75, c, f"=$F$75-SUM({start_L}75:{pre_comp_L}75)")
            else:
                ws.cell(75, c, 0)
            ws.cell(76, c, f"={L}75")

            # 총 사업비 합계 & 세전 당기순이익 (R77~R78)
            ws.cell(77, c, f"={L}32+{L}43+{L}51+{L}58+{L}67+{L}73+{L}76")
            ws.cell(78, c, f"={L}15+{L}18+{L}21-{L}77")

        # 7) Financing Waterfall (R80~R88) & Ⅵ. PF 트렌치 상세 스케줄 (R106~R118)
        # 트렌치 헤더 및 메타데이터(A~H열) 구성
        tranche_header_row = 106
        ws.cell(tranche_header_row, 2, "Ⅵ. 본 PF 트렌치별(선순위·중순위·후순위) 조달·상환·이자 상세 스케줄 (기표: 후→중→선 / 상환: 선→중→후)")
        self._copy_cell_style(ws.cell(101, 2), ws.cell(tranche_header_row, 2))

        senior_lim_k = int(round(float(inputs['pf_senior_eok']) * 100000))
        mezz_lim_k = int(round(float(inputs['pf_mezz_eok']) * 100000))
        junior_lim_k = int(round(float(inputs['pf_junior_eok']) * 100000))
        senior_rate = float(inputs['pf_senior_rate_pct']) / 100.0
        mezz_rate = float(inputs['pf_mezz_rate_pct']) / 100.0
        junior_rate = float(inputs['pf_junior_rate_pct']) / 100.0
        init_draw_k = int(round(float(inputs.get('pf_init_draw_eok', 0.0)) * 100000))

        tranche_meta = [
            (107, "1-1", "선순위(Senior) 대출 인출", senior_lim_k, "천원", senior_rate, f"={sum_L}107", f"=C107/$C$85", "최초 기표 3순위 (미인출 잔여분) + 공사 중 추가인출"),
            (108, "1-2", "선순위(Senior) 대출 상환", "-", "천원", "1순위 상환", f"={sum_L}108", "-", "중간 분양대금 유입 시 선순위 우선 상환 + 준공 완제"),
            (109, "1-3", "선순위(Senior) 기말 잔액", "=C107", "천원", "한도 내 추가인출", f"={last_m_L}109", "-", "기초잔액 + 인출 - 상환 (잔여한도 = C107 - 전월잔액)"),
            (110, "1-4", "선순위(Senior) 당월 이자", f"=MAX({first_L}109:{last_m_L}109)", "천원", "=E107", f"={sum_L}110", f"=F110/$F$90", "전월 선순위 잔액 × 선순위 금리 / 12"),
            (111, "2-1", "중순위(Mezzanine) 대출 인출", mezz_lim_k, "천원", mezz_rate, f"={sum_L}111", f"=C111/$C$85", "최초 기표 2순위 (후순위 인출 후 잔여 기표액)"),
            (112, "2-2", "중순위(Mezzanine) 대출 상환", "-", "천원", "2순위 상환", f"={sum_L}112", "-", "준공 시 선순위 완제 후 2순위 상환"),
            (113, "2-3", "중순위(Mezzanine) 기말 잔액", "=C111", "천원", "최초기표 2순위", f"={last_m_L}113", "-", "기초잔액 + 인출 - 상환"),
            (114, "2-4", "중순위(Mezzanine) 당월 이자", f"=MAX({first_L}113:{last_m_L}113)", "천원", "=E111", f"={sum_L}114", f"=F114/$F$90", "전월 중순위 잔액 × 중순위 금리 / 12"),
            (115, "3-1", "후순위(Junior) 대출 인출", junior_lim_k, "천원", junior_rate, f"={sum_L}115", f"=C115/$C$85", "최초 기표 1순위 (기표액 내 최우선 인출)"),
            (116, "3-2", "후순위(Junior) 대출 상환", "-", "천원", "3순위 상환", f"={sum_L}116", "-", "준공 시 선·중순위 완제 후 3순위 상환"),
            (117, "3-3", "후순위(Junior) 기말 잔액", "=C115", "천원", "최초기표 1순위", f"={last_m_L}117", "-", "기초잔액 + 인출 - 상환"),
            (118, "3-4", "후순위(Junior) 당월 이자", f"=MAX({first_L}117:{last_m_L}117)", "천원", "=E115", f"={sum_L}118", f"=F118/$F$90", "전월 후순위 잔액 × 후순위 금리 / 12"),
        ]
        for r_t, no_s, name_s, c_val, d_val, e_val, f_val, g_val, h_val in tranche_meta:
            for col_i, val_i in enumerate((no_s, name_s, c_val, d_val, e_val, f_val, g_val, h_val), start=1):
                cell = ws.cell(r_t, col_i, val_i)
                self._copy_cell_style(ws.cell(102, col_i), cell)
            # 금리 셀 % 서식
            if r_t in (107, 110, 111, 114, 115, 118):
                ws.cell(r_t, 5).number_format = '0.00%'
            for c_m in range(first_col, chk_col + 1):
                src_r = 103 if r_t in (110, 114, 118) else 102
                self._copy_cell_style(orig_month_styles[src_r], ws.cell(r_t, c_m))
            self._copy_cell_style(orig_sum_styles[103], ws.cell(r_t, sum_col))
            self._copy_cell_style(orig_chk_styles[103], ws.cell(r_t, chk_col))

        # 본PF 총 한도 & 가중평균 금리를 트렌치 합계에 수식 연동
        ws['C69'] = "=C107+C111+C115"
        ws['C70'] = "=C107+C111+C115"
        ws['C85'] = "=C107+C111+C115"
        ws['E71'] = "=IF((C107+C111+C115)>0, (C107*E107+C111*E111+C115*E115)/(C107+C111+C115), 0)"
        ws['E85'] = f"한도 {round((senior_lim_k + mezz_lim_k + junior_lim_k) / 100000, 1):,.1f}억"

        # 월별 Waterfall + 트렌치 수식 생성 (M01 ~ M{T})
        for m in range(1, T + 1):
            c = m_col(m)
            L = get_column_letter(c)
            pL = get_column_letter(c - 1) if m > 1 else None

            ws.cell(80, c, 0 if m == 1 else f"={pL}88")
            ws.cell(81, c, f"={L}25")
            ws.cell(82, c, f"={L}32+{L}43+{L}51+{L}58+{L}67+{L}69+{L}70+{L}72+{L}76")

            # 각 트렌치 당월 이자 (전월 잔액 × 각 트렌치 금리 / 12)
            ws.cell(110, c, 0 if m == 1 else f"=ROUND({pL}109*$E$107/12, 0)")
            ws.cell(114, c, 0 if m == 1 else f"=ROUND({pL}113*$E$111/12, 0)")
            ws.cell(118, c, 0 if m == 1 else f"=ROUND({pL}117*$E$115/12, 0)")
            # R83 총 당월 PF 이자 = 선+중+후 합계
            ws.cell(83, c, f"={L}110+{L}114+{L}118")

            # 각 트렌치 인출 (최초기표: 후순위 -> 중순위 -> 선순위 / 추가기표: 선순위 잔여한도 내)
            if m == pf_m:
                if init_draw_k > 0:
                    init_expr = f"MIN($C$85, MAX({init_draw_k}, {L}82+{L}83-{L}80-{L}81+1000000))"
                else:
                    init_expr = f"MIN($C$85, MAX(17000000, {L}82+{L}83-{L}80-{L}81+1000000))"
                ws.cell(115, c, f"=MIN($C$115, {init_expr})")
                ws.cell(111, c, f"=MIN($C$111, MAX(0, ({init_expr})-{L}115))")
                ws.cell(107, c, f"=MIN($C$107, MAX(0, ({init_expr})-{L}115-{L}111))")
            elif pf_m < m < comp_m:
                # 추가 기표는 선순위 잔여 한도 내에서만 인출
                ws.cell(115, c, 0)
                ws.cell(111, c, 0)
                ws.cell(107, c, f"=IF({L}80+{L}81-{L}82-{L}83<0, MIN(MAX(0, $C$107-{pL}109), -({L}80+{L}81-{L}82-{L}83)), 0)")
            else:
                ws.cell(115, c, 0)
                ws.cell(111, c, 0)
                ws.cell(107, c, 0)

            # R85 총 당월 PF 인출 = 선+중+후
            ws.cell(85, c, f"={L}107+{L}111+{L}115")

            # R84 재원 과부족
            ws.cell(84, c, f"={L}80+{L}81+{L}85-{L}82-{L}83")

            # 각 트렌치 상환 (중간 분양대금: 선순위 우선 상환 / 준공월: 선 -> 중 -> 후 순으로 상환)
            if start_m <= m < comp_m:
                ws.cell(108, c, f"=IF({L}84>31500000, MIN({pL}109, {L}84-31500000), 0)")
                ws.cell(112, c, 0)
                ws.cell(116, c, 0)
            elif m == comp_m:
                # 준공월: 선순위 -> 중순위 -> 후순위 순으로 전액 상환
                ws.cell(108, c, f"={pL}109")
                ws.cell(112, c, f"={pL}113")
                ws.cell(116, c, f"={pL}117")
            else:
                ws.cell(108, c, 0)
                ws.cell(112, c, 0)
                ws.cell(116, c, 0)

            # R86 총 당월 PF 상환 = 선+중+후
            ws.cell(86, c, f"={L}108+{L}112+{L}116")

            # 각 트렌치 기말 잔액
            ws.cell(109, c, f"={L}107-{L}108" if m == 1 else f"={pL}109+{L}107-{L}108")
            ws.cell(113, c, f"={L}111-{L}112" if m == 1 else f"={pL}113+{L}111-{L}112")
            ws.cell(117, c, f"={L}115-{L}116" if m == 1 else f"={pL}117+{L}115-{L}116")

            # R87 총 기말 PF 잔액 = 선+중+후
            ws.cell(87, c, f"={L}109+{L}113+{L}117")
            ws.cell(88, c, f"={L}84-{L}86")

            # 8) 중도금 대출 누적잔액 & 대납이자 & 준공월 상환회수 (R102~R104)
            # 자납: 대출잔액 0 / 이자후불제: 선납 후 준공월 회수 / 무이자: 사업자 전액 부담
            if start_m <= m < comp_m:
                ws.cell(102, c, f'=IF(02_건축개요및면적표!$C$41="자납", 0, SUM(${first_L}$17:{L}17)+SUM(${first_L}$20:{L}20))')
            else:
                ws.cell(102, c, 0)

            if start_m < m <= comp_m:
                ws.cell(103, c, f"=ROUND({pL}102*$E$103/12, 0)")
            else:
                ws.cell(103, c, 0)

            if m == comp_m:
                ws.cell(104, c, f'=IF(02_건축개요및면적표!$C$41="이자후불제", -{sum_L}103, 0)')
            else:
                ws.cell(104, c, 0)

        # 9) F열 요약 수식 재연결
        ws['F24'] = f"=SUM({first_L}77:{pre_pf_L}77)+1000000"
        ws['F55'] = f"={pf_m - 1}*20000+(C55-{pf_m - 1})*30000"
        ws['F70'] = f"=ROUND(C70*E70*({trust_months}/12), 0)"
        ws['F71'] = f"={sum_L}71"
        ws['F72'] = f"={sum_L}72"
        ws['F81'] = f"={sum_L}81"
        ws['F82'] = f"={sum_L}82"
        ws['F83'] = f"={sum_L}83"
        ws['F85'] = f"={sum_L}85"
        ws['F86'] = f"={sum_L}86"
        ws['F87'] = f"={last_m_L}87"
        ws['F88'] = f"={last_m_L}88"
        ws['F99'] = f"={last_m_L}88"
        ws['F102'] = f"=MAX({first_L}102:{pre_comp_L}102)"
        ws['F103'] = f"={sum_L}103"
        ws['F104'] = f"={sum_L}104"

        # 10) 집행 합계(sum_col) & 정합성 검증(chk_col) 열 수식 재연결
        sum_rows = [
            7, 8, 10, 12,
            15, 16, 17, 18, 19, 20, 21, 22, 23, 24, 25,
            28, 29, 30, 31, 32,
            34, 35, 36, 37, 38, 39, 40, 41, 42, 43,
            45, 46, 47, 48, 49, 50, 51,
            53, 54, 55, 56, 57, 58,
            60, 61, 62, 63, 64, 65, 66, 67,
            69, 70, 71, 72, 73,
            75, 76, 77, 78,
            81, 82, 83, 85, 86,
            103, 104,
            107, 108, 110, 111, 112, 114, 115, 116, 118,
        ]
        for r in sum_rows:
            ws.cell(r, sum_col, f"=SUM({first_L}{r}:{last_m_L}{r})")
            if r in (7, 8, 10, 12):
                ws.cell(r, chk_col, f"={sum_L}{r}-1")
            else:
                ws.cell(r, chk_col, f"={sum_L}{r}-F{r}")

        for r in (9, 11, 13):
            ws.cell(r, sum_col, f"={last_m_L}{r}")
            ws.cell(r, chk_col, f"={sum_L}{r}-1")

        ws.cell(80, sum_col, 0)
        ws.cell(80, chk_col, 0)
        ws.cell(84, sum_col, "=F84")
        ws.cell(84, chk_col, 0)
        ws.cell(87, sum_col, f"={last_m_L}87")
        ws.cell(87, chk_col, 0)
        ws.cell(88, sum_col, f"={last_m_L}88")
        ws.cell(88, chk_col, f"={sum_L}88-F99")
        ws.cell(102, sum_col, f"={last_m_L}102")
        ws.cell(102, chk_col, 0)
        for r_bal in (109, 113, 117):
            ws.cell(r_bal, sum_col, f"={last_m_L}{r_bal}")
            ws.cell(r_bal, chk_col, 0)

        # 11) 01_총괄대시보드 C18의 본PF 초기기표 셀 참조(Q85 -> pf_L85) 동기화
        if '01_총괄대시보드' in wb.sheetnames:
            ws1 = wb['01_총괄대시보드']
            c18_val = ws1['C18'].value
            if isinstance(c18_val, str) and 'Q85' in c18_val:
                ws1['C18'] = c18_val.replace('Q85', f'{pf_L}85').replace('M09', f'M{pf_m:02d}')

    def generate_report(self, user_inputs):
        """
        사용자 입력값을 원본 엑셀 템플릿에 주입하고,
        설계개요(층수/사업기간)에 맞춰 타임라인·중도금·잔금·수식을 자동 재구축하여 바이너리 반환
        """
        inputs = {**DEFAULT_TEMPLATE_INPUTS, **(user_inputs or {})}
        sch = self.compute_schedule(inputs)

        # data_only=False로 로드하여 수식과 서식 100% 보존
        wb = openpyxl.load_workbook(self.template_path, data_only=False)
        wb.calculation.calcMode = 'auto'
        wb.calculation.fullCalcOnLoad = True

        # --- [02_건축개요및면적표] 시트 셀 매핑 ---
        ws_arch = wb['02_건축개요및면적표']
        land_m2 = float(inputs['land_area_m2'])
        deduct_m2 = float(inputs['deduct_area_m2'])
        net_land_m2 = max(0.0, land_m2 - deduct_m2)

        ws_arch['C8'] = land_m2
        ws_arch['E8'] = deduct_m2
        ws_arch['C9'] = net_land_m2
        ws_arch['E11'] = float(inputs['coverage_ratio_pct']) / 100.0
        ws_arch['E12'] = float(inputs['far_pct']) / 100.0
        ws_arch['C13'] = float(inputs['gfa_above_m2'])
        ws_arch['C14'] = float(inputs['gfa_below_m2'])
        ws_arch['C16'] = f"지하 {sch['floors_below']}층 ~ 지상 {sch['floors_above']}층"

        # 세대수 및 상가 면적 연동 (D21:D24, F25, G25)
        apt_a = int(inputs.get('apt_84a_units', 120))
        apt_b = int(inputs.get('apt_84b_units', 69))
        ot_a = int(inputs.get('ot_84a_units', 26))
        ot_b = int(inputs.get('ot_84b_units', 26))
        ret_excl = float(inputs.get('retail_excl_py', 374.34))
        ret_sales = float(inputs.get('retail_sales_py', 499.13))
        parking_tot = int(inputs.get('parking_total', 354))

        ws_arch['D21'] = apt_a
        ws_arch['D22'] = apt_b
        ws_arch['D23'] = ot_a
        ws_arch['D24'] = ot_b
        ws_arch['F25'] = ret_excl
        ws_arch['G25'] = ret_sales
        tot_units = apt_a + apt_b + ot_a + ot_b
        ws_arch['C17'] = f"총 {tot_units}세대/실 (아파트 {apt_a + apt_b}세대, 오피스텔 {ot_a + ot_b}실)"
        ws_arch['E17'] = f"총 {parking_tot}대"
        ws_arch['C26'] = f"{tot_units}세대(실)"

        # 공기 산정표 (D31, D32, F36, F37 -> F35, F38 수식 자동 연동)
        ws_arch['D31'] = sch['floors_below']
        ws_arch['D32'] = sch['floors_above']
        ws_arch['F36'] = sch['pre_months']
        ws_arch['F37'] = sch['settle_months']
        ws_arch['C35'] = f"지하{sch['floors_below']}층~지상{sch['floors_above']}층 적정 공기 ({sch['const_months']}개월)"
        ws_arch['C38'] = f"착공 전 {sch['pre_months']}M + 본공사 {sch['const_months']}M + 정산 {sch['settle_months']}M = 총 {sch['total_months']}개월"

        # 상품별 평당 분양가 (천원/평)
        price_apt = int(inputs['price_apt_py_k'])
        price_ot = int(inputs['price_ot_py_k'])
        price_retail = int(inputs['price_retail_py_k'])

        ws_arch['J21'] = price_apt     # 84A
        ws_arch['J22'] = price_apt     # 84B
        ws_arch['J23'] = price_ot      # 84OA
        ws_arch['J24'] = price_ot      # 84OB
        ws_arch['J25'] = price_retail  # 근린생활시설

        # 중도금 대출 조건 (자납 / 이자후불제 / 무이자)
        mid_type = str(inputs.get('mid_interest_type', '이자후불제'))
        ws_arch['C41'] = mid_type
        ws_arch['E41'] = 0.0 if mid_type == '자납' else (float(inputs['mid_loan_ratio_pct']) / 100.0)
        ws_arch['C42'] = 0.0 if mid_type == '자납' else (float(inputs['mid_loan_rate_pct']) / 100.0)

        # --- [03_사업수지및CashFlow_통합] 시트 고정 입력 셀 매핑 ---
        ws_cf = wb['03_사업수지및CashFlow_통합']
        # 03 시트 표시용 수량 연동
        ws_cf['C15'] = apt_a + apt_b
        ws_cf['C18'] = ot_a + ot_b
        ws_cf['C21'] = ret_sales
        ws_cf['E15'] = price_apt
        ws_cf['E18'] = price_ot
        ws_cf['E21'] = price_retail

        # 토지비 및 세율 (억원 -> 천원 변환: * 100,000)
        ws_cf['F28'] = int(round(float(inputs['land_purchase_eok']) * 100000))
        ws_cf['E29'] = float(inputs['land_tax_pct']) / 100.0

        # 공사비 및 용역비 단가 (천원)
        ws_cf['E34'] = int(inputs['const_cost_py_k'])
        ws_cf['E39'] = int(inputs['design_cost_py_k'])
        ws_cf['E40'] = int(inputs['supervision_cost_py_k'])
        ws_cf['F42'] = int(round(float(inputs['permit_service_eok']) * 100000))

        # 마케팅 및 부대비
        ws_cf['E49'] = float(inputs['ad_ratio_pct']) / 100.0
        ws_cf['E50'] = int(inputs['sales_fee_unit_k'])
        ws_cf['F57'] = int(round(float(inputs['trust_fee_eok']) * 100000))
        ws_cf['F75'] = int(round(float(inputs['contingency_eok']) * 100000))

        # 본 PF 수수료율 (한도 및 가중평균 금리는 _rebuild_cashflow_sheet에서 트렌치 합계 수식으로 자동 연동)
        ws_cf['E69'] = float(inputs['pf_fee_pct']) / 100.0

        # --- 동적 사업기간/중도금/잔금/수식 전체 재구축 ---
        self._rebuild_cashflow_sheet(wb, inputs, sch)

        # 바이너리 객체로 저장 (Streamlit 다운로드용)
        output = io.BytesIO()
        wb.save(output)
        output.seek(0)
        return output

    @staticmethod
    def _format_cell_value(val, number_format=None):
        """
        - 엑셀 서식에 '%'가 있으면 100을 곱해 소수점 2자리 '%'로 표시
        - 일반 숫자는 천단위 콤마 + 소수점 3자리 반올림(2자리 표시)
        """
        if val is None or val == '':
            return ''
        if isinstance(val, float) and pd.isna(val):
            return ''
        if isinstance(val, bool):
            return str(val)
        if isinstance(val, (int, float)):
            if number_format and '%' in str(number_format):
                pct_val = round(float(val) * 100, 2)
                return f"{pct_val:,.2f}%"
            rounded = round(float(val), 2)
            if rounded == int(rounded):
                return f"{int(rounded):,}"
            return f"{rounded:,.2f}"
        return str(val)

    def get_preview_data(self):
        """
        UI 미리보기를 위해 원본 엑셀의 모든 시트를 서식(% 포함)과 함께 깔끔하게 읽어옴
        """
        wb = openpyxl.load_workbook(self.template_path, data_only=True)
        sheets_data = {}
        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            rows_formatted = []
            for r in range(1, ws.max_row + 1):
                row_vals = []
                for c in range(1, ws.max_column + 1):
                    cell = ws.cell(r, c)
                    row_vals.append(self._format_cell_value(cell.value, cell.number_format))
                rows_formatted.append(row_vals)

            df = pd.DataFrame(rows_formatted)
            df = df.replace('', pd.NA).dropna(how='all').dropna(axis=1, how='all').fillna('')
            df.columns = [f"열 {i+1}" for i in range(len(df.columns))]
            sheets_data[sheet_name] = df.reset_index(drop=True)
        wb.close()
        return sheets_data

    def get_preview_sheets_with_merges(self):
        """
        원본 엑셀의 실제 병합 셀(colspan/rowspan) 정보를 100% 보존하여
        HTML 테이블 렌더링용 데이터(rows, merges, skip, num_cols)를 반환
        """
        wb = openpyxl.load_workbook(self.template_path, data_only=True)
        result = {}
        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            max_r, max_c = ws.max_row, ws.max_column

            # 실제 내용이 있는 행/열 범위 탐색 (외곽 빈 행/열만 제거, 내부 좌표 유지)
            non_empty_rows = set()
            non_empty_cols = set()
            for r in range(1, max_r + 1):
                for c in range(1, max_c + 1):
                    v = ws.cell(r, c).value
                    if v is not None and str(v).strip() != '':
                        non_empty_rows.add(r)
                        non_empty_cols.add(c)
            if not non_empty_rows:
                result[sheet_name] = {'rows': [], 'merges': {}, 'skip': set(), 'num_cols': 0}
                continue

            min_r, end_r = min(non_empty_rows), max(non_empty_rows)
            min_c, end_c = min(non_empty_cols), max(non_empty_cols)

            # 완전히 빈 중간 행은 제외하되, 병합 범위가 걸친 행은 유지
            merge_covered_rows = set()
            for mr in ws.merged_cells.ranges:
                if mr.max_row >= min_r and mr.min_row <= end_r:
                    for rr in range(max(min_r, mr.min_row), min(end_r, mr.max_row) + 1):
                        merge_covered_rows.add(rr)

            kept_rows = [r for r in range(min_r, end_r + 1) if r in non_empty_rows or r in merge_covered_rows]
            kept_cols = list(range(min_c, end_c + 1))

            row_map = {r: idx for idx, r in enumerate(kept_rows)}
            col_map = {c: idx for idx, c in enumerate(kept_cols)}

            # 병합 셀 매핑
            merges = {}
            skip = set()
            for mr in ws.merged_cells.ranges:
                r1 = max(min_r, mr.min_row)
                r2 = min(end_r, mr.max_row)
                c1 = max(min_c, mr.min_col)
                c2 = min(end_c, mr.max_col)
                if r1 not in row_map or c1 not in col_map:
                    continue
                mapped_r = [row_map[r] for r in range(r1, r2 + 1) if r in row_map]
                mapped_c = [col_map[c] for c in range(c1, c2 + 1) if c in col_map]
                if not mapped_r or not mapped_c:
                    continue
                top_r, top_c = mapped_r[0], mapped_c[0]
                rs = mapped_r[-1] - top_r + 1
                cs = mapped_c[-1] - top_c + 1
                if rs > 1 or cs > 1:
                    merges[(top_r, top_c)] = (rs, cs)
                    for rr in range(top_r, top_r + rs):
                        for cc in range(top_c, top_c + cs):
                            if (rr, cc) != (top_r, top_c):
                                skip.add((rr, cc))

            rows_data = []
            for r in kept_rows:
                row_vals = []
                for c in kept_cols:
                    cell = ws.cell(r, c)
                    row_vals.append(self._format_cell_value(cell.value, cell.number_format))
                rows_data.append(row_vals)

            result[sheet_name] = {
                'rows': rows_data,
                'merges': merges,
                'skip': skip,
                'num_cols': len(kept_cols),
            }
        wb.close()
        return result

    def get_dashboard_metrics(self):
        wb = openpyxl.load_workbook(self.template_path, data_only=True)
        ws = wb['03_사업수지및CashFlow_통합']
        metrics = {
            '총분양매출': ws['F90'].value,
            '총순사업비': ws['F94'].value,
            '세전당기순이익': ws['F95'].value,
            '손익분기분양률': ws['F96'].value,
        }
        wb.close()
        return metrics

    @staticmethod
    def parse_design_overview(uploaded_file):
        """
        업로드된 설계개요 파일(.xlsx, .csv, .pdf)에서 건축개요 및 층수 핵심 수치를 자동 추출
        반환: (추출된 딕셔너리, 추출 로그 리스트)
        """
        filename = uploaded_file.name.lower()
        extracted = {}
        logs = []

        def _to_float(val):
            if val is None or isinstance(val, bool):
                return None
            if isinstance(val, (int, float)):
                return float(val)
            s = str(val).replace(',', '').strip()
            m = re.search(r'-?\d+(?:\.\d+)?', s)
            return float(m.group()) if m else None

        def _extract_floors_from_text(txt):
            mb = re.search(r'지하\s*(\d+)\s*층', txt)
            ma = re.search(r'지상\s*(\d+)\s*층', txt)
            if mb and 'floors_below' not in extracted:
                extracted['floors_below'] = int(mb.group(1))
                logs.append(f"지하 층수: {extracted['floors_below']}층")
            if ma and 'floors_above' not in extracted:
                extracted['floors_above'] = int(ma.group(1))
                logs.append(f"지상 층수: {extracted['floors_above']}층")

        # 1) 엑셀 파일(.xlsx) 파싱
        if filename.endswith('.xlsx'):
            file_bytes = io.BytesIO(uploaded_file.getvalue())
            wb = openpyxl.load_workbook(file_bytes, data_only=True)

            if '02_건축개요및면적표' in wb.sheetnames:
                ws = wb['02_건축개요및면적표']
                mapping = [
                    ('land_area_m2', 'C8', '공부상 대지면적(㎡)'),
                    ('deduct_area_m2', 'E8', '제척 면적(㎡)'),
                    ('coverage_ratio_pct', 'E11', '계획 건폐율(%)'),
                    ('far_pct', 'E12', '계획 용적률(%)'),
                    ('gfa_above_m2', 'C13', '지상 연면적(㎡)'),
                    ('gfa_below_m2', 'C14', '지하 연면적(㎡)'),
                    ('floors_below', 'D31', '지하 층수'),
                    ('floors_above', 'D32', '지상 층수'),
                    ('pre_months', 'F36', '착공 전 기간(개월)'),
                    ('settle_months', 'F37', '정산 기간(개월)'),
                ]
                for key, coord, label in mapping:
                    v = _to_float(ws[coord].value)
                    if v is not None:
                        if key in ('coverage_ratio_pct', 'far_pct') and v <= 20:
                            v = round(v * 100, 3)
                        if key in ('floors_below', 'floors_above', 'pre_months', 'settle_months'):
                            v = int(round(v))
                        extracted[key] = v
                        logs.append(f"{label}: {v:,.2f}" if isinstance(v, float) else f"{label}: {v}")
            else:
                keyword_rules = [
                    ('land_area_m2', ['대지면적', '부지면적']),
                    ('deduct_area_m2', ['제척면적', '제척 면적', '기부채납']),
                    ('coverage_ratio_pct', ['건폐율']),
                    ('far_pct', ['용적률']),
                    ('gfa_above_m2', ['지상연면적', '지상 연면적']),
                    ('gfa_below_m2', ['지하연면적', '지하 연면적']),
                ]
                for sname in wb.sheetnames:
                    ws = wb[sname]
                    for r in range(1, min(ws.max_row + 1, 80)):
                        for c in range(1, min(ws.max_column + 1, 15)):
                            cell_val = ws.cell(r, c).value
                            if not isinstance(cell_val, str):
                                continue
                            _extract_floors_from_text(cell_val)
                            txt = cell_val.replace(' ', '')
                            for key, kws in keyword_rules:
                                if key in extracted:
                                    continue
                                if any(kw.replace(' ', '') in txt for kw in kws):
                                    candidates = [ws.cell(r, c + dc).value for dc in (1, 2, 3) if c + dc <= ws.max_column]
                                    if r + 1 <= ws.max_row:
                                        candidates.append(ws.cell(r + 1, c).value)
                                    for cand in candidates:
                                        num = _to_float(cand)
                                        if num is not None and num > 0:
                                            if key in ('coverage_ratio_pct', 'far_pct') and num < 15:
                                                num = round(num * 100, 3)
                                            if '평' in cell_val and '㎡' not in cell_val and key.endswith('_m2'):
                                                num = round(num * 3.305785, 2)
                                            extracted[key] = num
                                            logs.append(f"{key}: {num:,.2f}")
                                            break
            wb.close()

        # 2) CSV 또는 PDF 텍스트 파싱
        elif filename.endswith('.csv') or filename.endswith('.pdf'):
            text_blob = ""
            if filename.endswith('.csv'):
                text_blob = uploaded_file.getvalue().decode('utf-8', errors='ignore')
            else:
                with pdfplumber.open(io.BytesIO(uploaded_file.getvalue())) as pdf:
                    for page in pdf.pages[:10]:
                        text_blob += "\n" + (page.extract_text() or "")

            _extract_floors_from_text(text_blob)
            regex_rules = [
                ('land_area_m2', r'(?:대지\s*면적|부지\s*면적)[^\d\n]{0,20}([\d,]+\.\d+|[\d,]+)'),
                ('deduct_area_m2', r'(?:제척\s*면적)[^\d\n]{0,20}([\d,]+\.\d+|[\d,]+)'),
                ('coverage_ratio_pct', r'건폐율[^\d\n]{0,20}([\d,]+\.\d+|[\d,]+)'),
                ('far_pct', r'용적률[^\d\n]{0,20}([\d,]+\.\d+|[\d,]+)'),
                ('gfa_above_m2', r'지상\s*연면적[^\d\n]{0,20}([\d,]+\.\d+|[\d,]+)'),
                ('gfa_below_m2', r'지하\s*연면적[^\d\n]{0,20}([\d,]+\.\d+|[\d,]+)'),
            ]
            for key, pat in regex_rules:
                m = re.search(pat, text_blob)
                if m:
                    num = float(m.group(1).replace(',', ''))
                    extracted[key] = num
                    logs.append(f"{key}: {num:,.2f}")

        return extracted, logs

    def calculate_realtime_summary(self, user_inputs):
        """
        사이드바 입력값 및 동적 사업기간 기반으로 웹앱 화면에서 즉시 KPI를 실시간 계산
        """
        inputs = {**DEFAULT_TEMPLATE_INPUTS, **(user_inputs or {})}
        sch = self.compute_schedule(inputs)

        land_m2 = float(inputs['land_area_m2'])
        deduct_m2 = float(inputs['deduct_area_m2'])
        net_land_m2 = max(0.0, land_m2 - deduct_m2)
        net_land_py = net_land_m2 / 3.305785
        gfa_above_m2 = float(inputs['gfa_above_m2'])
        gfa_below_m2 = float(inputs['gfa_below_m2'])
        total_gfa_m2 = gfa_above_m2 + gfa_below_m2
        total_gfa_py = total_gfa_m2 / 3.305785
        gfa_above_py = gfa_above_m2 / 3.305785

        apt_units_tot = int(inputs.get('apt_84a_units', 120)) + int(inputs.get('apt_84b_units', 69))
        ot_units_tot = int(inputs.get('ot_84a_units', 26)) + int(inputs.get('ot_84b_units', 26))
        tot_units_all = apt_units_tot + ot_units_tot

        apt_sales_py = apt_units_tot * (6559.77 / 189.0)
        ot_sales_py = ot_units_tot * (2582.68 / 52.0)
        retail_sales_py = float(inputs.get('retail_sales_py', 499.13))

        price_apt = float(inputs['price_apt_py_k'])
        price_ot = float(inputs['price_ot_py_k'])
        price_retail = float(inputs['price_retail_py_k'])

        rev_apt_k = round(apt_sales_py * price_apt)
        rev_ot_k = round(ot_sales_py * price_ot)
        rev_retail_k = round(retail_sales_py * price_retail)
        total_rev_k = rev_apt_k + rev_ot_k + rev_retail_k

        land_cost_k = round(float(inputs['land_purchase_eok']) * 100000)
        land_tax_k = round(land_cost_k * (float(inputs['land_tax_pct']) / 100.0))
        land_legal_k = round(land_cost_k * 0.004)
        land_etc_k = 500000
        total_land_k = land_cost_k + land_tax_k + land_legal_k + land_etc_k

        const_unit_k = float(inputs['const_cost_py_k'])
        direct_const_k = round(total_gfa_py * const_unit_k)
        infra_k = round(total_gfa_py * 100)
        art_k = round(direct_const_k * 0.001)
        permit_cond_k = 500000
        design_k = round(total_gfa_py * float(inputs['design_cost_py_k']))
        supervision_k = round(total_gfa_py * float(inputs['supervision_cost_py_k']))
        permit_svc_k = round(float(inputs['permit_service_eok']) * 100000)
        total_const_k = direct_const_k + infra_k + art_k + permit_cond_k + design_k + supervision_k + permit_svc_k

        mh_rent_k = 12 * 45000
        mh_build_k = 350 * 5000
        mh_op_k = 12 * 42500
        hug_sales_k = round((rev_apt_k * 0.7) * 0.0035 * (sch['const_months'] / 12.0))
        ad_k = round(total_rev_k * (float(inputs['ad_ratio_pct']) / 100.0))
        sales_agency_k = round(tot_units_all * float(inputs['sales_fee_unit_k']))
        total_sales_cost_k = mh_rent_k + mh_build_k + mh_op_k + hug_sales_k + ad_k + sales_agency_k

        advisory_k = 200000
        admin_k = (sch['pf_m'] - 1) * 20000 + (sch['total_months'] - (sch['pf_m'] - 1)) * 30000
        trust_k = round(float(inputs['trust_fee_eok']) * 100000)
        total_admin_k = advisory_k + admin_k + trust_k

        preserv_tax_k = round(direct_const_k * 0.0316)
        prop_tax_k = round(land_cost_k * 0.01)
        school_tax_k = round(rev_apt_k * 0.004)
        traffic_tax_k = round(gfa_above_py * 80)
        sewage_tax_k = tot_units_all * 2100
        infra_levy_k = round(direct_const_k * 0.002)
        total_tax_k = preserv_tax_k + prop_tax_k + school_tax_k + traffic_tax_k + sewage_tax_k + infra_levy_k

        pf_months = max(1, sch['completion_m'] - sch['pf_m'] + 1)
        senior_eok = float(inputs['pf_senior_eok'])
        mezz_eok = float(inputs['pf_mezz_eok'])
        junior_eok = float(inputs['pf_junior_eok'])
        pf_limit_eok = senior_eok + mezz_eok + junior_eok
        pf_limit_k = round(pf_limit_eok * 100000)
        pf_fee_k = round(pf_limit_k * (float(inputs['pf_fee_pct']) / 100.0))
        hug_pf_k = round(pf_limit_k * 0.0048 * (pf_months / 12.0))
        # 트렌치별 가중평균 금리 반영 이자 추정 (후·중순위는 만기까지 유지, 선순위는 중간상환 반영)
        senior_int_k = round(senior_eok * 100000 * 0.35 * (float(inputs['pf_senior_rate_pct']) / 100.0) * (pf_months / 12.0))
        mezz_int_k = round(mezz_eok * 100000 * 0.90 * (float(inputs['pf_mezz_rate_pct']) / 100.0) * (pf_months / 12.0))
        junior_int_k = round(junior_eok * 100000 * 0.95 * (float(inputs['pf_junior_rate_pct']) / 100.0) * (pf_months / 12.0))
        pf_interest_k = senior_int_k + mezz_int_k + junior_int_k
        mid_type = str(inputs.get('mid_interest_type', '이자후불제'))
        raw_mid_interest_k = round(
            (rev_apt_k + rev_ot_k) * (float(inputs['mid_loan_ratio_pct']) / 100.0) * 0.5
            * (float(inputs['mid_loan_rate_pct']) / 100.0) * (sch['const_months'] / 12.0)
        )
        if mid_type == '자납':
            mid_prepay_k = 0
            mid_interest_k = 0
        elif mid_type == '이자후불제':
            mid_prepay_k = raw_mid_interest_k  # 공사 중 선납 후 잔금 시 회수
            mid_interest_k = 0
        else:  # 무이자 (사업자 부담)
            mid_prepay_k = raw_mid_interest_k
            mid_interest_k = raw_mid_interest_k
        total_finance_k = pf_fee_k + hug_pf_k + pf_interest_k + mid_interest_k

        contingency_k = round(float(inputs['contingency_eok']) * 100000)

        total_cost_k = total_land_k + total_const_k + total_sales_cost_k + total_admin_k + total_tax_k + total_finance_k + contingency_k
        net_profit_k = total_rev_k - total_cost_k
        bep_ratio = (total_cost_k / total_rev_k) if total_rev_k > 0 else 0.0

        kpis = {
            '총분양매출_억': round(total_rev_k / 100000, 2),
            '총순사업비_억': round(total_cost_k / 100000, 2),
            '세전당기순이익_억': round(net_profit_k / 100000, 2),
            '손익분기분양률_pct': round(bep_ratio * 100, 2),
            '실사용대지_평': round(net_land_py, 2),
            '총연면적_평': round(total_gfa_py, 2),
            '중도금_선납이자_억': round(mid_prepay_k / 100000, 2),
            '중도금_사업자부담_억': round(mid_interest_k / 100000, 2),
            '중도금_방식': mid_type,
            'schedule': sch,
        }
        return kpis, pd.DataFrame()

    def validate_feasibility(self, user_inputs):
        """
        정합성 검증(마지막 열 '정합성 검증' != 0) 및 재원 과부족(84행 < 0) 종합 점검
        """
        inputs = {**DEFAULT_TEMPLATE_INPUTS, **(user_inputs or {})}
        errors = []
        warnings = []

        land_m2 = float(inputs['land_area_m2'])
        deduct_m2 = float(inputs['deduct_area_m2'])
        net_land_m2 = land_m2 - deduct_m2
        cov_pct = float(inputs['coverage_ratio_pct'])
        far_pct = float(inputs['far_pct'])
        gfa_above_m2 = float(inputs['gfa_above_m2'])

        if net_land_m2 <= 0:
            errors.append(f"대지면적 정합성 오류: 제척 면적({deduct_m2:,.2f}㎡)이 공부상 대지면적({land_m2:,.2f}㎡) 이상입니다.")

        if cov_pct > 80.0:
            warnings.append(f"건폐율 상한 초과: 계획 건폐율({cov_pct:.2f}%)이 일반상업지역 법정 상한(80.00%)을 초과합니다.")

        if far_pct > 750.0:
            warnings.append(f"용적률 상한 초과: 계획 용적률({far_pct:.2f}%)이 기준 용적률(750.00%)을 초과합니다.")

        if net_land_m2 > 0:
            expected_above = net_land_m2 * (far_pct / 100.0)
            if expected_above > 0:
                diff_ratio = abs(gfa_above_m2 - expected_above) / expected_above * 100
                if diff_ratio > 5.0:
                    warnings.append(
                        f"연면적 정합성 주의: 입력한 지상 연면적({gfa_above_m2:,.2f}㎡)과 "
                        f"대지×용적률 산출치({expected_above:,.2f}㎡) 간 {diff_ratio:.1f}% 차이가 있습니다."
                    )

        kpis, _ = self.calculate_realtime_summary(inputs)
        if kpis['세전당기순이익_억'] < 0:
            errors.append(f"사업성 적자 경고: 현재 조건에서 세전 당기순이익이 {kpis['세전당기순이익_억']:,.2f} 억원(적자)입니다.")

        if kpis['손익분기분양률_pct'] > 100.0:
            errors.append(f"손익분기 분양률(BEP) 초과: BEP가 {kpis['손익분기분양률_pct']:.2f}%로 100% 완판 시에도 손실이 발생합니다.")

        # 원본 엑셀 마지막 열('정합성 검증') != 0 및 84행 재원 과부족 < 0 스캔
        wb = openpyxl.load_workbook(self.template_path, data_only=True)
        ws3 = wb['03_사업수지및CashFlow_통합']

        last_col = ws3.max_column
        last_col_letter = get_column_letter(last_col)
        consistency_errors = []
        for r in range(7, ws3.max_row + 1):
            val = ws3.cell(r, last_col).value
            if isinstance(val, (int, float)) and abs(float(val)) > 1e-6:
                item_name = ws3.cell(r, 2).value or f"{r}행"
                consistency_errors.append(f"{last_col_letter}{r} ({item_name}: {val:,.2f})")

        if consistency_errors:
            preview_str = ", ".join(consistency_errors[:5])
            extra = f" 외 {len(consistency_errors) - 5}건" if len(consistency_errors) > 5 else ""
            errors.append(f"정합성 검증 오류 (마지막 열 {last_col_letter}열 ≠ 0): {preview_str}{extra}")

        excel_neg_months = []
        for c in range(9, ws3.max_column + 1):
            val = ws3.cell(84, c).value
            if isinstance(val, (int, float)) and val < -0.5:
                m_label = ws3.cell(5, c).value or f"Col{c}"
                excel_neg_months.append((str(m_label), round(val / 100000, 2)))

        formula_err_tokens = ('#REF!', '#DIV/0!', '#VALUE!', '#NAME?', '#N/A', '#NUM!')
        for sname in wb.sheetnames:
            ws = wb[sname]
            for r in range(1, ws.max_row + 1):
                for c in range(1, ws.max_column + 1):
                    v = ws.cell(r, c).value
                    if isinstance(v, str) and any(tok in v for tok in formula_err_tokens):
                        errors.append(f"엑셀 수식 오류 감지: [{sname}] {ws.cell(r, c).coordinate} ({v})")
        wb.close()

        if excel_neg_months:
            min_m, min_v = min(excel_neg_months, key=lambda x: x[1])
            errors.append(f"원본 엑셀 재원 과부족 마이너스 감지: {len(excel_neg_months)}개 구간 (최저 {min_m}: {min_v:,.2f} 억원)")

        pf_limit_eok = float(inputs['pf_senior_eok']) + float(inputs['pf_mezz_eok']) + float(inputs['pf_junior_eok'])
        total_cost_eok = kpis['총순사업비_억']
        total_rev_eok = kpis['총분양매출_억']
        est_equity_eok = 374.6
        est_peak_need_eok = total_cost_eok * 0.78 - (total_rev_eok * 0.15)
        est_net_cash = (pf_limit_eok + est_equity_eok) - est_peak_need_eok

        if est_net_cash < 0:
            errors.append(
                f"재원 과부족 마이너스 예상: 본PF 한도({pf_limit_eok:,.1f}억) + 기본 에쿼티({est_equity_eok:,.1f}억) 대비 "
                f"추정 최대 자금소요({est_peak_need_eok:,.1f}억)가 커서 약 {est_net_cash:,.2f} 억원 자금 부족이 예상됩니다."
            )

        return {
            'errors': errors,
            'warnings': warnings,
            'est_net_cash_eok': round(est_net_cash, 2),
        }
