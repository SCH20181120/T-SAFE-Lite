import unittest
from io import BytesIO
import pandas as pd
from pypdf import PdfReader
from report_stats import month_options, monthly_frame, report_summary, monthly_conclusion
from report_utils import export_report


class ReportTests(unittest.TestCase):
    def test_monthly_screen_with_stale_report_module(self):
        import report_stats
        from importlib import reload
        # 실행 중인 서버가 새 기능이 없는 이전 모듈을 보유한 상황입니다.
        del report_stats.previous_summary
        report_stats._report_source_version = 'old-version'
        try:
            self.test_monthly_screen()
            self.assertTrue(callable(report_stats.previous_summary))
        finally:
            reload(report_stats)

    def test_previous_month_missing_and_year_boundary(self):
        from report_stats import previous_summary, change_text
        frame = self.frame()
        month, previous = previous_summary(frame, '2026-10')
        self.assertEqual(month, '2026-09')
        self.assertEqual(previous['total'], 4)
        month, previous = previous_summary(frame, '2026-01')
        self.assertEqual(month, '2025-12')
        self.assertIsNone(previous)
        from report_stats import summary_for_month, previous_month_of
        self.assertEqual(previous_month_of('2026-01'), '2025-12')
        self.assertEqual(previous_month_of('2026-08'), '2026-07')
        separate = self.frame()
        self.assertEqual(summary_for_month(separate, '2026-09')['total'], 4)
        self.assertIsNone(summary_for_month(separate, '2026-07'))
        self.assertIsNone(summary_for_month(None, '2026-07'))
        self.assertEqual(change_text(5, None), '전월 비교자료 없음')
        self.assertEqual(change_text(5, 3), '전월 대비 +2건 (전월 3건)')
        self.assertEqual(change_text(3, 5), '전월 대비 -2건 (전월 5건)')
        self.assertEqual(change_text(3, 3), '전월 대비 ±0건 (전월 3건)')
        self.assertEqual(change_text(1246, 0), '전월 대비 +1,246건 (전월 0건)')
    def frame(self):
        rows = [
            ['2026-09-01', '2.1, 2.2.5', '기준일치', '일치', '적정'],
            ['2026-09-30 23:59', '2.1', '기준불일치 후보', '불일치', '부적정'],
            ['2026-09-15', '', '자료부족', '확인필요', '미검토'],
            ['2026-09-15', '1.1', '분석대상 제외', '해당없음', '적정'],
            ['2026-10-01', '2.1', '기준일치', '일치', '적정'],
            [None, '', '자료부족', '확인필요', '미검토'],
        ]
        frame = pd.DataFrame(rows, columns=['처방일자', '선택 적응증', '수혈 적정성 자동검토', '체크리스트 일치성', '담당자 최종판정'])
        frame['Case_ID'] = ['CASE-SECRET'+str(i) for i in range(6)]
        frame['담당자 메모'] = 'PRIVATE-MEMO'
        frame['성명'] = 'PRIVATE-NAME'
        return frame

    def test_month_boundaries_and_counts(self):
        frame = self.frame()
        self.assertEqual(month_options(frame), (['2026-10', '2026-09'], 1))
        result = report_summary(monthly_frame(frame, '2026-09'))
        self.assertEqual((result['total'], result['rbc'], result['excluded']), (4, 3, 1))
        self.assertEqual(result['indication_entered'], 3)
        self.assertEqual(result['rbc_indication_entered'], 2)
        self.assertEqual(result['final']['적정'], 1)
        self.assertEqual(result['final']['부적정'], 1)
        self.assertEqual(result['check_mismatch'], 1)
        self.assertEqual(sum(result['final'].values()), 3)
        self.assertIn('전체 수혈 사례 4건', monthly_conclusion(result, '2026-09'))

    def test_pdf_single_page_aggregate_and_saved_changes(self):
        frame = monthly_frame(self.frame(), '2026-09')
        frame.loc[2, '담당자 최종판정'] = '적정'
        raw = export_report(frame, {'month': '2026-09', 'opinion': '월간 검토 의견', 'missing_dates': 1})
        doc = PdfReader(BytesIO(raw))
        self.assertEqual(len(doc.pages), 1)
        body = doc.pages[0].extract_text()
        self.assertIn('최종 적정', body)
        self.assertIn('66.7%', body)
        self.assertNotIn('월간 검토 의견', body)
        for forbidden in ('CASE-SECRET', 'PRIVATE-MEMO', 'PRIVATE-NAME'):
            self.assertNotIn(forbidden, body)

    def test_empty_month_and_non_rbc(self):
        frame = self.frame()
        self.assertTrue(monthly_frame(frame, '2020-01').empty)
        result = report_summary(frame.iloc[[3]])
        self.assertEqual(result['rbc'], 0)
        self.assertEqual(sum(result['final'].values()), 0)
        raw = export_report(frame.iloc[[3]], {'month': '2026-09'})
        self.assertTrue(raw.startswith(b'%PDF'))

    def test_monthly_screen(self):
        from pathlib import Path
        from unittest.mock import patch
        from streamlit.testing.v1 import AppTest
        from openpyxl import Workbook
        book = Workbook()
        sheet = book.active
        sheet.append(['처방일자', '항목명', 'Hb', '나이', '진료과', '선택코드'])
        sheet.append(['2026-09-01', 'RBC', 6, 30, 'OS', '2.1'])
        sheet.append(['2026-10-01', 'RBC', 6, 30, 'OS', '2.1'])
        buf = BytesIO()
        book.save(buf)
        with patch('streamlit.file_uploader', side_effect=lambda label, **kw: None if kw.get('key', '').startswith('review_upload_') else BytesIO(buf.getvalue())):
            app = AppTest.from_file(str(Path(__file__).resolve().parents[1] / 'app.py')).run(timeout=30)
            self.assertFalse(app.exception)
            self.assertFalse(app.error)
            self.assertEqual([tab.label for tab in app.tabs], ['AI활용 1차 검토', '수혈관리실 검토', '월간보고'])
            app.radio(key='report_month').set_value('2026-09').run()
            self.assertFalse(app.error)
            self.assertTrue(any(item.label == '수혈 건수' and item.value == '1건' for item in app.metric))

    def test_multiple_indications_and_parent_category(self):
        from report_stats import indication_counts
        frame = pd.DataFrame({'선택 적응증': ['2.2, 2.2.5', '2.1, 2.2, 2.2.5', '', '2.1, 2.1', '2.2']})
        counts = indication_counts(frame)
        self.assertEqual(counts['selected_code_count'], 7)
        self.assertEqual(counts['effective_code_count'], 5)
        self.assertEqual(counts['multiple_cases'], 1)
        self.assertEqual(counts['single_cases'], 3)
        self.assertEqual(counts['extra_selections'], 1)
        summary = report_summary(monthly_frame(self.frame(), '2026-09'))
        self.assertEqual(summary['final_completed'], 2)

    def test_memo_count_is_separate_from_final_status(self):
        frame = self.frame()
        frame['담당자 메모'] = ['검토 완료', '  ', None, '추가 자료 기록', '', '다른 날짜 메모']
        frame.loc[1, '담당자 최종판정'] = '추가자료 확인'
        summary = report_summary(monthly_frame(frame, '2026-09'))
        self.assertEqual(summary['memo_entered'], 2)
        self.assertEqual(summary['final']['추가자료 확인'], 1)
        self.assertEqual(report_summary(frame.drop(columns='담당자 메모'))['memo_entered'], 0)

    def test_display_labels_do_not_change_rules(self):
        from report_stats import indication_chart_data
        from rule_engine import analyze_case
        data = indication_chart_data({'4.3': 1, '2.2.8': 3, '2.2.1': 2})
        self.assertEqual(list(data.index), ['심혈관계 질환', '과다출혈', '조혈모세포이식'])
        self.assertEqual(data.loc['심혈관계 질환', '선택 건수'], 2)
        self.assertEqual(data.loc['과다출혈', '선택 건수'], 3)
        self.assertIn('조혈모세포이식', data.index)
        result, detail = analyze_case({'codes': ['2.2.8'], 'Hb': 8, 'RBC': True})
        self.assertEqual(result['수혈 적정성 자동검토'], '기준일치')
        self.assertIn('의사판단', detail[0]['판단근거'])


if __name__ == '__main__':
    unittest.main()
