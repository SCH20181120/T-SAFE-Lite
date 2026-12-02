import unittest
from io import BytesIO
import pandas as pd
from openpyxl import load_workbook
from rule_engine import analyze_case
from export_utils import export_excel, import_reviews, restore_review_file


class ReviewImportTests(unittest.TestCase):
    def setUp(self):
        self.frame = pd.DataFrame([analyze_case({'Case_ID': f'CASE-{i:06}', 'codes': ['2.1'], 'Hb': 6.0, 'RBC': True})[0] for i in (1, 2)])

    def edited(self, frame=None, edit=None, batch='batch-a'):
        book = load_workbook(BytesIO(export_excel(self.frame if frame is None else frame, batch_id=batch)))
        sheet = book['분석결과']
        columns = {c.value: c.column for c in sheet[1]}
        sheet.cell(2, columns['담당자 최종판정'], '적정')
        sheet.cell(2, columns['담당자 메모'], '검토 완료')
        if edit:
            edit(sheet, columns)
        buf = BytesIO()
        book.save(buf)
        return buf.getvalue()

    def test_reordered_subset_and_no_auto_changes(self):
        before = self.frame.copy(deep=True)
        changes = import_reviews(self.edited(self.frame.iloc[[1]]), self.frame, 'batch-a')
        self.assertEqual(changes.iloc[0]['Case_ID'], 'CASE-000002')
        self.assertEqual(changes.iloc[0]['담당자 최종판정'], '적정')
        pd.testing.assert_frame_equal(before, self.frame)
        changes = import_reviews(self.edited(self.frame.iloc[::-1]), self.frame, 'batch-a')
        self.assertEqual(changes.iloc[0]['Case_ID'], 'CASE-000002')

    def test_wrong_batch_and_changed_auto(self):
        # 파일/코드 버전 연결키가 바뀌어도 동일 입력 사례는 수용합니다.
        self.assertEqual(len(import_reviews(self.edited(batch='old-version'), self.frame, 'batch-a')), 1)
        with self.assertRaises(ValueError):
            import_reviews(self.edited(edit=lambda s,c: s.cell(2,c['Hb'],9)), self.frame, 'batch-a')
        different = self.frame.copy()
        different.loc[0, 'Hb'] = 9
        with self.assertRaises(ValueError):
            import_reviews(self.edited(), different, 'batch-a')

    def test_restore_without_original(self):
        restored, details, warnings = restore_review_file(self.edited())
        self.assertEqual(len(restored), 2)
        self.assertEqual(restored.iloc[0]['담당자 최종판정'], '적정')
        self.assertEqual(restored.iloc[0]['담당자 메모'], '검토 완료')
        self.assertEqual(restored.iloc[1]['담당자 최종판정'], '미검토')
        self.assertTrue(warnings)
        # 다시 다운로드/복원해도 저장된 내용과 연결키가 유지됩니다.
        again, _, _ = restore_review_file(export_excel(restored))
        self.assertEqual(again.iloc[0]['담당자 메모'], '검토 완료')

    def test_auto_explanation_update_does_not_block_review(self):
        current = self.frame.copy()
        current['판단근거'] = '업데이트된 설명문'
        self.assertEqual(len(import_reviews(self.edited(), current)), 1)
        with self.assertRaises(ValueError):
            restore_review_file(self.edited(edit=lambda s,c: s.cell(2,c['판단근거'],'수정된 자동근거')))

    def test_ui_restore_mode_without_source(self):
        from pathlib import Path
        from unittest.mock import patch
        from streamlit.testing.v1 import AppTest
        data = BytesIO(self.edited())
        def uploader(label, **kw):
            return data if kw.get('key') == 'main_upload_수정본만 불러오기' else None
        with patch('streamlit.file_uploader', side_effect=uploader):
            app = AppTest.from_file(str(Path(__file__).resolve().parents[1]/'app.py')).run(timeout=30)
            app.radio(key='input_mode').set_value('수정본만 불러오기').run()
            self.assertFalse(app.exception)
            self.assertFalse(app.error)
            self.assertEqual(app.session_state['results'].iloc[0]['담당자 최종판정'], '적정')

    def test_duplicate_invalid_and_formula(self):
        for action in [lambda s,c: s.cell(3,c['Case_ID'],'CASE-000001'),
                       lambda s,c: s.cell(2,c['담당자 최종판정'],'자동적정'),
                       lambda s,c: s.cell(2,c['담당자 메모'],'=1+1')]:
            with self.subTest(action=action), self.assertRaises(ValueError):
                import_reviews(self.edited(edit=action), self.frame, 'batch-a')

    def test_idempotent_and_memo_clear(self):
        self.assertTrue(import_reviews(export_excel(self.frame), self.frame).empty)
        self.frame.loc[0, '담당자 메모'] = '이전 메모'
        changes = import_reviews(self.edited(edit=lambda s,c: setattr(s.cell(2,c['담당자 메모']), 'value', None)), self.frame, 'batch-a')
        self.assertEqual(changes.iloc[0]['담당자 메모'], '')

    def test_ui_apply_updates_monthly_counts(self):
        from pathlib import Path
        from unittest.mock import patch
        from streamlit.testing.v1 import AppTest
        from openpyxl import Workbook
        book = Workbook()
        sheet = book.active
        sheet.append(['처방일자','항목명','Hb','선택코드'])
        sheet.append(['2026-09-01','RBC',6,'2.1'])
        source = BytesIO(); book.save(source)
        upload = {'review': None}
        def uploader(label, **kw):
            return upload['review'] if kw.get('key','').startswith('review_upload_') else source
        with patch('streamlit.file_uploader', side_effect=uploader):
            app = AppTest.from_file(str(Path(__file__).resolve().parents[1]/'app.py')).run(timeout=30)
            import hashlib
            batch = hashlib.sha256(repr(app.session_state['upload_key']).encode()).hexdigest()
            upload['review'] = BytesIO(self.edited(app.session_state['results'], batch=batch))
            app.run()
            self.assertFalse(app.error)
            app.button(key='apply_reviews').click().run()
            self.assertFalse(app.exception)
            self.assertFalse(app.error)
            self.assertEqual(app.session_state['results'].iloc[0]['담당자 최종판정'], '적정')
            self.assertTrue(any(item.label == '최종 적정' and item.value == '1건' for item in app.metric))
