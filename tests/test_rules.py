import unittest
from rule_engine import analyze_case


class RuleTests(unittest.TestCase):
    def test_other_hb_reason_and_surgery_are_distinct(self):
        for hb, reason in [(5.4, 'Hb 8 미만'), (6.5, 'Hb 8 미만'), (6.5, 'Hb 저하'), (7, 'Hb 저하')]:
            result, _ = self.run_case('5.1', hb, reason=reason)
            self.assertEqual(result['수혈 적정성 자동검토'], '기준일치')
            self.assertEqual(result['체크리스트 일치성'], '일치')
            self.assertEqual(result['담당자 최종판정'], '미검토')
        for hb, reason in [(7.1, 'Hb 저하'), (None, 'Hb 저하'), (0, 'Hb 저하'), (6, ''), (6, 'Hb 저하 아님'), (6, '기타 사유')]:
            self.assertEqual(self.run_case('5.1', hb, reason=reason)[0]['수혈 적정성 자동검토'], '추가확인')
        for hb in [5.3, 5.6]:
            result, _ = self.run_case('3.1', hb)
            self.assertEqual(result['수혈 적정성 자동검토'], '추가확인')
            self.assertIn('수술 시행여부 확인', result['추가확인사항'])

    def test_subcriteria_boundaries_and_ns_alias(self):
        from rule_engine import evaluate_rule
        for code in [f'2.2.{i}' for i in range(1,9)]:
            for hb in [6.9,10.1]:
                self.assertEqual(evaluate_rule(code, {'Hb':hb,'Age':70,'진료과':'NS'})['평가결과'],'불일치')
            self.assertEqual(evaluate_rule(code, {'Hb':None})['평가결과'],'자료부족')
        for hb in [7,10]:
            self.assertEqual(evaluate_rule('2.2.8', {'Hb':hb})['평가결과'],'기준일치')
        for dept in ['NS','NR']:
            for code in ['2.2.2','3.2']:
                self.assertEqual(evaluate_rule(code, {'Hb':8,'진료과':dept})['평가결과'],'기준일치')

    def test_cs_surgical_disease(self):
        from rule_engine import evaluate_rule
        for hb in [8, 8.9]:
            self.assertEqual(evaluate_rule('3.2', {'Hb':hb,'진료과':'CS'})['평가결과'], '기준일치')
        self.assertEqual(evaluate_rule('3.2', {'Hb':7.9,'진료과':'CS'})['평가결과'], '불일치')
        result, _ = self.run_case('3.2', 8.9, 40, 'CS')
        self.assertEqual(result['담당자 최종판정'], '미검토')

    def test_cs_counts_as_cardiovascular(self):
        from rule_engine import evaluate_rule
        for dept in ['MC', 'CS', ' cs ']:
            r = evaluate_rule('2.2.1', {'Hb': 8.5, '진료과': dept})
            self.assertEqual(r['평가결과'], '기준일치')
            self.assertIn('MC/CS', r['조건'])
        self.assertEqual(evaluate_rule('2.2.1', {'Hb': 8.5, '진료과': 'GS'})['평가결과'], '불일치')
        self.assertEqual(evaluate_rule('2.2.1', {'Hb': 10.5, '진료과': 'CS'})['평가결과'], '불일치')
        result, _ = self.run_case('2.2,2.2.1', 8.1, 37, 'CS')
        self.assertEqual(result['수혈 적정성 자동검토'], '기준일치')
        self.assertEqual(result['체크리스트 일치성'], '일치')

    def run_case(self, code, hb=None, age=None, dept='OS', reason=''):
        return analyze_case({'codes': code.split(','), 'Hb': hb, 'Age': age, '진료과': dept, '기타사유': reason, 'RBC': True})

    def test_01(self):
        r, _ = self.run_case('2.1', 6.5)
        self.assertEqual((r['수혈 적정성 자동검토'], r['체크리스트 일치성']), ('기준일치', '일치'))

    def test_02(self):
        r, d = self.run_case('2.1', 8, 70)
        self.assertEqual(d[0]['평가결과'], '불일치')
        self.assertIn('2.2.5', r['실제 일치 기준'])
        self.assertEqual((r['수혈 적정성 자동검토'], r['체크리스트 일치성']), ('기준일치', '불일치'))

    def test_03(self):
        self.assertEqual(self.run_case('2.2.5', 7, 65)[0]['수혈 적정성 자동검토'], '기준일치')

    def test_04(self):
        self.assertEqual(self.run_case('2.2.5', 10, 65)[0]['수혈 적정성 자동검토'], '기준일치')

    def test_05(self):
        self.assertEqual(self.run_case('2.2.5', 10.1, 70)[1][0]['평가결과'], '불일치')

    def test_06(self):
        r, _ = self.run_case('2.2.6', 8, 0)
        self.assertEqual((r['수혈 적정성 자동검토'], r['체크리스트 일치성']), ('추가확인', '확인필요'))
        self.assertIn('실제 생후 6개월 이하 여부 확인 필요', r['추가확인사항'])

    def test_07(self):
        r, _ = self.run_case('3.1', 7.9)
        self.assertEqual(r['수혈 적정성 자동검토'], '추가확인')
        self.assertIn('수술 시행여부 확인', r['추가확인사항'])

    def test_08(self):
        r, d = self.run_case('3.2', 8, dept=' MC ')
        self.assertEqual(r['수혈 적정성 자동검토'], '기준일치')
        self.assertEqual(d[0]['판단근거'], '수술질환')

    def test_09(self):
        _, d = self.run_case('3.2', 8)
        self.assertEqual(d[0]['평가결과'], '불일치')
        self.assertTrue(any(x['구분'] == '대체검색' for x in d))

    def test_10(self):
        r, d = self.run_case('4.1')
        self.assertEqual(r['수혈 적정성 자동검토'], '기준일치')
        self.assertEqual(d[0]['판단근거'], '간이식')

    def test_11(self):
        r, _ = self.run_case('5.1', reason='기타 임상적 사유')
        self.assertEqual(r['수혈 적정성 자동검토'], '추가확인')
        self.assertIn('기타 임상적 사유', r['추가확인사항'])

    def test_12(self):
        for hb in [None, '', ' ', '-', 'NULL', 'NaN', 'abc', float('inf')]:
            r, _ = self.run_case('2.1', hb)
            self.assertEqual(r['수혈 적정성 자동검토'], '자료부족')
            self.assertIn('Hb 미입력', r['판단근거'])

    def test_multiple_and_selected_only(self):
        r, d = self.run_case('2.1,2.2.5', 8, 70)
        self.assertEqual(r['체크리스트 일치성'], '일치')
        self.assertEqual(d[0]['평가결과'], '불일치')
        r, _ = self.run_case('2.2.8', 8)
        self.assertEqual(r['수혈 적정성 자동검토'], '기준일치')
        self.assertEqual(r['체크리스트 일치성'], '일치')
        r, d = self.run_case('2.1', 11, 30)
        self.assertFalse(any(x['Rule ID'] in ['1.1', '1.2', '2.2.8', '4.1'] for x in d))
        self.assertEqual(r['수혈 적정성 자동검토'], '기준불일치 후보')

    def test_low_hb_22_and_departments(self):
        r, _ = self.run_case('2.2.5', 6, 65)
        self.assertEqual((r['수혈 적정성 자동검토'], r['체크리스트 일치성']), ('기준일치', '불일치'))
        for code, dept in [('2.2.1', 'mc'), ('2.2.2', 'NR'), ('2.2.3', 'GS'), ('2.2.4', 'MP'), ('2.2.7', 'MH')]:
            self.assertEqual(self.run_case(code, 8, dept=dept)[0]['수혈 적정성 자동검토'], '기준일치')

    def test_remaining_selected_codes_and_missing_data(self):
        for code in ['1.1', '1.2', '3.3', '4.1', '4.2', '4.3']:
            self.assertEqual(self.run_case(code)[0]['수혈 적정성 자동검토'], '기준일치')
        self.assertEqual(self.run_case('2.2.5', 8)[0]['수혈 적정성 자동검토'], '자료부족')
        self.assertEqual(self.run_case('2.2.1', 8, dept='')[0]['수혈 적정성 자동검토'], '자료부족')
        self.assertEqual(self.run_case('2.2.6', 8, 1)[1][0]['평가결과'], '불일치')
        self.assertEqual(self.run_case('2.2', 8, 30)[0]['수혈 적정성 자동검토'], '추가확인')
        self.assertEqual(self.run_case('9.9', 8, 30)[0]['수혈 적정성 자동검토'], '추가확인')
        r, _ = self.run_case('2.1,4.1')
        self.assertEqual(r['수혈 적정성 자동검토'], '기준일치')


class PipelineTests(unittest.TestCase):
    def test_hospital_merged_headers(self):
        from io import BytesIO
        from openpyxl import Workbook
        from excel_parser import read_excel
        book = Workbook()
        ws = book.active
        ws.append(['성명', '나\n이', '진료과', '항목명', 'Hb', None, 'Platelet Count', None, '만성빈혈', None, None, '기타', None])
        ws.append([None, None, None, None, '검사일자', '결과', '검사일자', '결과', 2.2, '2.2.5', '2.2.8', 5.1, '사유'])
        for region in ['A1:A2', 'B1:B2', 'C1:C2', 'D1:D2', 'E1:F1', 'G1:H1', 'I1:K1', 'L1:M1']:
            ws.merge_cells(region)
        ws.append(['가상인물', 65, 'OS', 'RBC', '2026-09-01', 8, '2026-09-01', 123, 1, 1, 0, 0, ''])
        ws.append(['가상인물', 40, 'OS', 'RBC', None, None, None, 123, 1, 0, 1, 0, ''])
        ws.append(['가상인물', 40, 'OS', 'RBC', None, 8, None, 123, 0, 0, 0, 1, '가상 기타 사유'])
        buf = BytesIO()
        book.save(buf)
        cases, warnings, _ = read_excel(buf.getvalue())
        self.assertFalse(warnings)
        self.assertEqual(len(cases), 3)
        self.assertEqual(cases[0]['Hb'], 8)
        self.assertEqual(cases[0]['Age'], 65)
        self.assertEqual(cases[0]['codes'], ['2.2', '2.2.5'])
        result, details = analyze_case(cases[0])
        self.assertEqual(result['체크리스트 일치성'], '일치')
        self.assertEqual(details[0]['평가결과'], '상위항목')
        self.assertNotIn('하위 적응증', result['추가확인사항'])
        result, _ = analyze_case(cases[1])
        self.assertEqual(result['수혈 적정성 자동검토'], '자료부족')
        self.assertEqual(result['체크리스트 일치성'], '확인필요')
        self.assertEqual(cases[2]['기타사유'], '가상 기타 사유')
        self.assertNotIn('성명', cases[0])
        # 파서 단독뿐 아니라 실제 업로드 화면에서도 병합 양식이 인식되어야 합니다.
        from pathlib import Path
        from unittest.mock import patch
        from streamlit.testing.v1 import AppTest
        with patch('streamlit.file_uploader', side_effect=lambda label, **kw: None if kw.get('key', '').startswith('review_upload_') else BytesIO(buf.getvalue())):
            app = AppTest.from_file(str(Path(__file__).resolve().parents[1] / 'app.py')).run(timeout=30)
            self.assertFalse(app.exception)
            self.assertFalse(app.error)
            self.assertEqual(app.session_state['warnings'], [])
            self.assertEqual(len(app.session_state['results']), 3)
            self.assertEqual(app.session_state['results'].iloc[0]['선택 적응증'], '2.2, 2.2.5')

    @staticmethod
    def workbook():
        from io import BytesIO
        from openpyxl import Workbook
        book = Workbook()
        ws = book.active
        ws.append(['성명', '환자명', '등록번호', '환자번호', '항목명', 'Hb 결과', '나이', '진료과', '2.1', '2.2.5', '선택코드', '기타사유'])
        ws.append(['가상성명', '가상환자', 'FAKE001', 'FAKE002', 'Packed RBC', 8.3, 71, ' os ', 1, 0, '', ''])
        ws.append(['가상성명', '가상환자', 'FAKE003', 'FAKE004', 'FFP', 6, 40, 'MC', 1, 0, '', ''])
        ws.append(['가상성명', '가상환자', 'FAKE005', 'FAKE006', 'prbc', 8, 20, ' mc ', 0, 0, '5.1', '=1+1'])
        buffer = BytesIO()
        book.save(buffer)
        return buffer.getvalue()

    def test_excel_roundtrip_privacy_and_review_export(self):
        from io import BytesIO
        import pandas as pd
        from openpyxl import load_workbook
        from excel_parser import read_excel
        from export_utils import export_excel
        from rule_engine import review_mask
        raw = self.workbook()
        records, warnings, _ = read_excel(raw)
        self.assertFalse(warnings)
        self.assertEqual(records[0]['Case_ID'], 'CASE-000001')
        self.assertEqual(records[2]['진료과'], 'MC')
        rows, details = [], {}
        for case in records:
            row, detail = analyze_case(case)
            rows.append(row)
            details[case['Case_ID']] = detail
        frame = pd.DataFrame(rows)
        self.assertEqual(frame.iloc[1]['수혈 적정성 자동검토'], '분석대상 제외')
        frame.loc[0, ['담당자 최종판정', '담당자 메모']] = ['적정', '=1+1']
        exported = export_excel(frame, details)
        book = load_workbook(BytesIO(exported))
        ws = book['분석결과']
        self.assertEqual(ws.freeze_panes, 'A2')
        self.assertTrue(ws['A1'].font.bold)
        self.assertTrue(ws.auto_filter.ref)
        all_values = str([list(sheet.values) for sheet in book])
        for secret in ['성명', '환자명', '등록번호', '환자번호', '가상성명', 'FAKE001']:
            self.assertNotIn(secret, all_values)
        self.assertEqual(ws.cell(2, ws.max_column-1).value, '=1+1')
        self.assertEqual(ws.cell(2, ws.max_column-1).data_type, 's')
        filtered = frame[review_mask(frame)]
        self.assertEqual(len(filtered), 2)
        review_book = load_workbook(BytesIO(export_excel(filtered, details)))
        self.assertEqual(review_book['분석결과'].max_row, 3)
        self.assertNotIn('CASE-000002', str(list(review_book['Rule 상세'].values)))
        self.assertEqual(load_workbook(BytesIO(raw)).active['A2'].value, '가상성명')

    def test_missing_headers_and_code_extraction(self):
        import pandas as pd
        from excel_parser import parse_frame, extract_codes
        records, warnings, _ = parse_frame(pd.DataFrame([{'항목명': 'RBC', 'Hb': 6, '선택코드': '2.1'}]))
        self.assertTrue(any('나이' in warning for warning in warnings))
        self.assertEqual(analyze_case(records[0])[0]['수혈 적정성 자동검토'], '기준일치')
        self.assertEqual(extract_codes('2.2.5, 2.1'), ['2.2.5', '2.1'])
        records, _, _ = parse_frame(pd.DataFrame([{'항목명': 'RBC', 'Hb': 8, '나이': 65, '2.2.5 고령자': 'Y'}]))
        self.assertEqual(records[0]['codes'], ['2.2.5'])

    def test_streamlit_upload_review_and_filters(self):
        from io import BytesIO
        from pathlib import Path
        from unittest.mock import patch
        from streamlit.testing.v1 import AppTest
        uploaded = BytesIO(self.workbook())
        with patch('streamlit.file_uploader', side_effect=lambda label, **kw: None if kw.get('key', '').startswith('review_upload_') else uploaded):
            app = AppTest.from_file(str(Path(__file__).resolve().parents[1] / 'app.py')).run(timeout=30)
            self.assertFalse(app.exception)
            self.assertFalse(app.error)
            self.assertEqual(len(app.session_state['results']), 3)
            app.selectbox[-1].select('적정')
            app.text_area(key='case_memo_CASE-000001').input('가상 검토 완료')
            app.button[0].click().run()
            self.assertFalse(app.exception)
            self.assertFalse(app.error)
            self.assertEqual(app.session_state['results'].iloc[0]['담당자 최종판정'], '적정')
            self.assertEqual(app.session_state['results'].iloc[0]['담당자 메모'], '가상 검토 완료')
            app.checkbox[0].uncheck().run()
            app.text_input(key='case_search').input('CASE-000002').run()
            self.assertFalse(app.error)
            self.assertEqual(app.selectbox[1].value, 'CASE-000002')
        with patch('streamlit.file_uploader', return_value=None):
            empty = AppTest.from_file(str(Path(__file__).resolve().parents[1] / 'app.py')).run()
            self.assertFalse(empty.exception)
        with patch('streamlit.file_uploader', return_value=BytesIO(b'not an excel file')):
            invalid = AppTest.from_file(str(Path(__file__).resolve().parents[1] / 'app.py')).run()
            self.assertFalse(invalid.exception)
            self.assertTrue(invalid.error)


if __name__ == '__main__':
    unittest.main()
