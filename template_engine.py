import io
import re
import openpyxl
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
    # 4) 금융 및 중도금 조건
    'pf_limit_eok': 1290.0,         # 본 PF 약정한도 (억원)
    'pf_fee_pct': 1.2,              # 본 PF 금융수수료율 (%)
    'pf_interest_pct': 5.0,         # 본 PF 대출금리 (연 %)
    'mid_loan_ratio_pct': 60.0,     # 중도금 대출 비율 (%)
    'mid_loan_rate_pct': 4.5,       # 중도금 대출 금리 (연 %)
}


class ExcelTemplateEngine:
    def __init__(self, template_path="부동산개발_사업성분석_보고서.xlsx"):
        self.template_path = template_path

    def get_sheet_names(self):
        """원본 엑셀의 시트 목록 반환"""
        wb = openpyxl.load_workbook(self.template_path, read_only=True)
        names = wb.sheetnames
        wb.close()
        return names

    def generate_report(self, user_inputs):
        """
        사용자 입력값을 원본 엑셀 템플릿의 정확한 셀에 덮어씌우고 바이너리로 반환
        - data_only=False로 로드하여 수식과 서식·인쇄 양식을 100% 보존
        """
        inputs = {**DEFAULT_TEMPLATE_INPUTS, **(user_inputs or {})}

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

        # 상품별 평당 분양가 (천원/평)
        price_apt = int(inputs['price_apt_py_k'])
        price_ot = int(inputs['price_ot_py_k'])
        price_retail = int(inputs['price_retail_py_k'])

        ws_arch['J21'] = price_apt     # 84A
        ws_arch['J22'] = price_apt     # 84B
        ws_arch['J23'] = price_ot      # 84OA
        ws_arch['J24'] = price_ot      # 84OB
        ws_arch['J25'] = price_retail  # 근린생활시설

        # 중도금 대출 조건
        ws_arch['E41'] = float(inputs['mid_loan_ratio_pct']) / 100.0
        ws_arch['C42'] = float(inputs['mid_loan_rate_pct']) / 100.0

        # --- [03_사업수지및CashFlow_통합] 시트 셀 매핑 ---
        ws_cf = wb['03_사업수지및CashFlow_통합']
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

        # 본 PF 한도 및 금리/수수료
        pf_limit_k = int(round(float(inputs['pf_limit_eok']) * 100000))
        ws_cf['C69'] = pf_limit_k
        ws_cf['C70'] = pf_limit_k
        ws_cf['C85'] = pf_limit_k
        ws_cf['E69'] = float(inputs['pf_fee_pct']) / 100.0
        ws_cf['E71'] = float(inputs['pf_interest_pct']) / 100.0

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
            # 완전히 비어 있는 행/열 제거
            df = df.replace('', pd.NA).dropna(how='all').dropna(axis=1, how='all').fillna('')
            df.columns = [f"열 {i+1}" for i in range(len(df.columns))]
            sheets_data[sheet_name] = df.reset_index(drop=True)
        wb.close()
        return sheets_data

    def get_dashboard_metrics(self):
        """
        원본 엑셀의 캐시된 계산값(data_only=True)에서 주요 KPI 4종을 읽어옴
        """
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
        업로드된 설계개요 파일(.xlsx, .csv, .pdf)에서 건축개요 핵심 수치를 자동 추출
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

        # 1) 엑셀 파일(.xlsx) 파싱
        if filename.endswith('.xlsx'):
            file_bytes = io.BytesIO(uploaded_file.getvalue())
            wb = openpyxl.load_workbook(file_bytes, data_only=True)

            # 레퍼런스 양식 시트가 있으면 우선 정밀 추출
            if '02_건축개요및면적표' in wb.sheetnames:
                ws = wb['02_건축개요및면적표']
                mapping = [
                    ('land_area_m2', 'C8', '공부상 대지면적(㎡)'),
                    ('deduct_area_m2', 'E8', '제척 면적(㎡)'),
                    ('coverage_ratio_pct', 'E11', '계획 건폐율(%)'),
                    ('far_pct', 'E12', '계획 용적률(%)'),
                    ('gfa_above_m2', 'C13', '지상 연면적(㎡)'),
                    ('gfa_below_m2', 'C14', '지하 연면적(㎡)'),
                ]
                for key, coord, label in mapping:
                    v = _to_float(ws[coord].value)
                    if v is not None:
                        if key in ('coverage_ratio_pct', 'far_pct') and v <= 20:
                            v = round(v * 100, 3)
                        extracted[key] = v
                        logs.append(f"{label}: {v:,.2f}")
            else:
                # 일반 설계개요 엑셀: 키워드 기반 탐색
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
                            txt = cell_val.replace(' ', '')
                            for key, kws in keyword_rules:
                                if key in extracted:
                                    continue
                                if any(kw.replace(' ', '') in txt for kw in kws):
                                    # 오른쪽 1~3칸 또는 아래 1칸에서 숫자 탐색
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
        사이드바 입력값 기반으로 웹앱 화면에서 즉시 사업수지(수량 × 단가 = 금액)를
        실시간 계산하여 KPI 및 산식 상세표(DataFrame)를 반환
        """
        inputs = {**DEFAULT_TEMPLATE_INPUTS, **(user_inputs or {})}

        # 1) 건축개요 계산 (단위: ㎡, 평)
        land_m2 = float(inputs['land_area_m2'])
        deduct_m2 = float(inputs['deduct_area_m2'])
        net_land_m2 = max(0.0, land_m2 - deduct_m2)
        net_land_py = net_land_m2 / 3.305785
        gfa_above_m2 = float(inputs['gfa_above_m2'])
        gfa_below_m2 = float(inputs['gfa_below_m2'])
        total_gfa_m2 = gfa_above_m2 + gfa_below_m2
        total_gfa_py = total_gfa_m2 / 3.305785
        gfa_above_py = gfa_above_m2 / 3.305785

        # 원본 기준 연면적 대비 상품별 분양면적 비례 스케일링
        base_total_gfa_py = (29701.50 + 12990.77) / 3.305785
        scale = (total_gfa_py / base_total_gfa_py) if base_total_gfa_py > 0 else 1.0

        apt_sales_py = 6559.77 * scale
        ot_sales_py = 2582.68 * scale
        retail_sales_py = 499.13 * scale

        price_apt = float(inputs['price_apt_py_k'])
        price_ot = float(inputs['price_ot_py_k'])
        price_retail = float(inputs['price_retail_py_k'])

        # 수입 (단위: 천원)
        rev_apt_k = round(apt_sales_py * price_apt)
        rev_ot_k = round(ot_sales_py * price_ot)
        rev_retail_k = round(retail_sales_py * price_retail)
        total_rev_k = rev_apt_k + rev_ot_k + rev_retail_k

        # 2) 지출 계산 (단위: 천원, 수량 × 단가/요율)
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
        hug_sales_k = round((rev_apt_k * 0.7) * 0.0035 * 3.0)
        ad_k = round(total_rev_k * (float(inputs['ad_ratio_pct']) / 100.0))
        sales_agency_k = round(241 * float(inputs['sales_fee_unit_k']))
        total_sales_cost_k = mh_rent_k + mh_build_k + mh_op_k + hug_sales_k + ad_k + sales_agency_k

        advisory_k = 200000
        admin_k = 8 * 20000 + (47 - 8) * 30000
        trust_k = round(float(inputs['trust_fee_eok']) * 100000)
        total_admin_k = advisory_k + admin_k + trust_k

        preserv_tax_k = round(direct_const_k * 0.0316)
        prop_tax_k = round(land_cost_k * 0.01)
        school_tax_k = round(rev_apt_k * 0.004)
        traffic_tax_k = round(gfa_above_py * 80)
        sewage_tax_k = 241 * 2100
        infra_levy_k = round(direct_const_k * 0.002)
        total_tax_k = preserv_tax_k + prop_tax_k + school_tax_k + traffic_tax_k + sewage_tax_k + infra_levy_k

        pf_limit_k = round(float(inputs['pf_limit_eok']) * 100000)
        pf_fee_k = round(pf_limit_k * (float(inputs['pf_fee_pct']) / 100.0))
        hug_pf_k = round(pf_limit_k * 0.0048 * (38 / 12))
        pf_interest_k = round(pf_limit_k * 0.55 * (float(inputs['pf_interest_pct']) / 100.0) * (38 / 12))
        mid_interest_k = round((rev_apt_k + rev_ot_k) * (float(inputs['mid_loan_ratio_pct']) / 100.0) * 0.5 * (float(inputs['mid_loan_rate_pct']) / 100.0) * (30 / 12))
        total_finance_k = pf_fee_k + hug_pf_k + pf_interest_k + mid_interest_k

        contingency_k = round(float(inputs['contingency_eok']) * 100000)

        total_cost_k = total_land_k + total_const_k + total_sales_cost_k + total_admin_k + total_tax_k + total_finance_k + contingency_k
        net_profit_k = total_rev_k - total_cost_k
        bep_ratio = (total_cost_k / total_rev_k) if total_rev_k > 0 else 0.0

        # 계산 방식(곱하기 산식) 상세 표 구성
        def fmt_eok(k_val):
            return f"{round(k_val / 100000, 2):,.2f}"

        rows = [
            ("Ⅰ. 수입", "아파트 분양매출", f"{apt_sales_py:,.2f} 평", "×", f"{price_apt:,.2f} 천원/평", fmt_eok(rev_apt_k), "공급면적 × 평당 분양가"),
            ("Ⅰ. 수입", "오피스텔 분양매출", f"{ot_sales_py:,.2f} 평", "×", f"{price_ot:,.2f} 천원/평", fmt_eok(rev_ot_k), "계약면적 × 평당 분양가"),
            ("Ⅰ. 수입", "상가 분양매출", f"{retail_sales_py:,.2f} 평", "×", f"{price_retail:,.2f} 천원/평", fmt_eok(rev_retail_k), "분양면적 × 평당 분양가"),
            ("1. 토지비", "토지매입비", f"{net_land_py:,.2f} 평", "÷/×", f"평당 {land_cost_k / max(net_land_py, 1):,.2f} 천원", fmt_eok(land_cost_k), "입력 토지매입비 (억원)"),
            ("1. 토지비", "토지 취득세", f"{land_cost_k / 100000:,.2f} 억원", "×", f"{inputs['land_tax_pct']:,.2f} %", fmt_eok(land_tax_k), "토지매입비 × 취득세율"),
            ("1. 토지비", "등기 법무비 및 실사부대비", f"{land_cost_k / 100000:,.2f} 억원", "×/+", "0.40% + 5.00억", fmt_eok(land_legal_k + land_etc_k), "토지매입비 × 0.40% + 5.00억"),
            ("2. 공사·용역", "직접 도급공사비", f"{total_gfa_py:,.2f} 평", "×", f"{const_unit_k:,.2f} 천원/평", fmt_eok(direct_const_k), "총 연면적(평) × 평당 공사비"),
            ("2. 공사·용역", "기반시설 인입비", f"{total_gfa_py:,.2f} 평", "×", "100.00 천원/평", fmt_eok(infra_k), "총 연면적(평) × 100천원"),
            ("2. 공사·용역", "건축 설계비", f"{total_gfa_py:,.2f} 평", "×", f"{inputs['design_cost_py_k']:,.2f} 천원/평", fmt_eok(design_k), "총 연면적(평) × 평당 설계비"),
            ("2. 공사·용역", "공사 감리비", f"{total_gfa_py:,.2f} 평", "×", f"{inputs['supervision_cost_py_k']:,.2f} 천원/평", fmt_eok(supervision_k), "총 연면적(평) × 평당 감리비"),
            ("2. 공사·용역", "예술장식·조건이행·인허가용역", "1 식", "+", "예술0.10%+5.00억+인허가", fmt_eok(art_k + permit_cond_k + permit_svc_k), "도급비×0.10% + 5.00억 + 인허가비"),
            ("3. 판매·마케팅", "모델하우스 임차·건립·운영", "12M / 350평", "×", "월임차+건립+운영", fmt_eok(mh_rent_k + mh_build_k + mh_op_k), "4,500만×12 + 500만×350 + 4,250만×12"),
            ("3. 판매·마케팅", "광고홍보비", f"{total_rev_k / 100000:,.2f} 억원", "×", f"{inputs['ad_ratio_pct']:,.2f} %", fmt_eok(ad_k), "총 분양매출 × 광고비율"),
            ("3. 판매·마케팅", "분양대행수수료 & HUG분양보증", "241 세대", "×", f"{inputs['sales_fee_unit_k']:,.2f} 천원/세대", fmt_eok(sales_agency_k + hug_sales_k), "세대수×단가 + HUG보증료"),
            ("4. 부대·일관", "자문료·일반관리비·신탁보수", "47 개월", "×/+", "관리비 + 신탁보수", fmt_eok(total_admin_k), "2.00억 + (8×0.20+39×0.30억) + 신탁보수"),
            ("5. 제세공과금", "보존등기·보유세·학교·교통·하수", "기준액", "×", "각 법정요율", fmt_eok(total_tax_k), "보존3.16% + 보유1.00% + 학교0.40% 등"),
            ("6. 금융비용", "본 PF 수수료 및 HUG 보증료", f"{pf_limit_k / 100000:,.2f} 억원", "×", f"{inputs['pf_fee_pct']:,.2f}% + 보증0.48%/년", fmt_eok(pf_fee_k + hug_pf_k), "PF한도 × 수수료율 + 연보증료"),
            ("6. 금융비용", "본 PF 이자 및 중도금 대납이자", f"{pf_limit_k / 100000:,.2f} 억원", "×", f"PF {inputs['pf_interest_pct']:,.2f}% / 중도금 {inputs['mid_loan_rate_pct']:,.2f}%", fmt_eok(pf_interest_k + mid_interest_k), "평균잔액 × 연금리 × 기간"),
            ("7. 예비비", "사업 예비비 (Contingency)", "1 식", "=", f"{inputs['contingency_eok']:,.2f} 억원", fmt_eok(contingency_k), "물가상승·리스크 예비비"),
        ]
        formula_df = pd.DataFrame(rows, columns=["비목 구분", "세부 항목", "수량 / 기준", "연산", "단가 / 요율", "산출 금액(억원)", "계산 방식 (산식)"])

        kpis = {
            '총분양매출_억': round(total_rev_k / 100000, 2),
            '총순사업비_억': round(total_cost_k / 100000, 2),
            '세전당기순이익_억': round(net_profit_k / 100000, 2),
            '손익분기분양률_pct': round(bep_ratio * 100, 2),
            '실사용대지_평': round(net_land_py, 2),
            '총연면적_평': round(total_gfa_py, 2),
        }
        return kpis, formula_df

    def validate_feasibility(self, user_inputs):
        """
        정합성 검증 및 재원 과부족(Net Cash Available) 마이너스 여부 종합 점검
        반환: {'errors': [...], 'warnings': [...], 'cash_deficit_summary': {...}}
        """
        inputs = {**DEFAULT_TEMPLATE_INPUTS, **(user_inputs or {})}
        errors = []
        warnings = []

        # 1) 건축개요 정합성 검증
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

        # 2) 사업수지 정합성 검증
        kpis, _ = self.calculate_realtime_summary(inputs)
        if kpis['세전당기순이익_억'] < 0:
            errors.append(f"사업성 적자 경고: 현재 조건에서 세전 당기순이익이 {kpis['세전당기순이익_억']:,.2f} 억원(적자)입니다.")

        if kpis['손익분기분양률_pct'] > 100.0:
            errors.append(f"손익분기 분양률(BEP) 초과: BEP가 {kpis['손익분기분양률_pct']:.2f}%로 100% 완판 시에도 손실이 발생합니다.")

        # 3) 원본 엑셀 정합성 검증 (가장 마지막 열 '정합성 검증' != 0) & 재원 과부족 (84행 < 0)
        wb = openpyxl.load_workbook(self.template_path, data_only=True)
        ws3 = wb['03_사업수지및CashFlow_통합']

        # 가장 마지막 열 (정합성 검증 열) 스캔
        last_col = ws3.max_column
        last_col_letter = openpyxl.utils.get_column_letter(last_col)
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

        # 84행 재원 과부족 마이너스 스캔
        excel_neg_months = []
        for c in range(9, ws3.max_column + 1):
            val = ws3.cell(84, c).value
            if isinstance(val, (int, float)) and val < -0.5:
                m_label = ws3.cell(4, c).value or f"Col{c}"
                excel_neg_months.append((str(m_label), round(val / 100000, 2)))

        # 수식 오류 셀 스캔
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

        # 입력값 연동 자금수지 과부족 체크 (본PF 한도 vs 최대 자금소요)
        pf_limit_eok = float(inputs['pf_limit_eok'])
        total_cost_eok = kpis['총순사업비_억']
        total_rev_eok = kpis['총분양매출_억']
        # 본공사 중 피크 자금부족 추정: (초기 토지·용역비 + 공사비 누적 - 초기 계약금/중도금 유입) 대비 PF 한도
        # 원본 기준 에쿼티 약 374.6억 + 본PF 1,290억 = 1,664.6억 수준 가용재원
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
