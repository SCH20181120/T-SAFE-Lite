"""촬영용 화면(demo/app_demo.py) 검증: 판정 동일성, 성명·등록번호 미표시, ①~④ 흐름."""
import sys
import unittest
from io import BytesIO
from pathlib import Path
from unittest.mock import patch

import pandas as pd
from openpyxl import Workbook, load_workbook

DEMO_DIR = Path(__file__).resolve().parents[1] / 'demo'
DEMO = str(DEMO_DIR / 'app_demo.py')
if str(DEMO_DIR) not in sys.path:
    sys.path.append(str(DEMO_DIR))
SECRETS = ['가상성명홍길동', 'REG-SECRET-0001', '가상진료의김']
BASE = ['Case ID', '진료과', '진단코드', 'Hb', '선택 적응증', '자동검토 결과', '판단근거']


def hospital_workbook():
    """병원 양식(2줄 머리글) 가상 데이터. 성명·등록번호·진료의 열에는 찾기 쉬운 가짜 값을 넣습니다."""
    book = Workbook()
    ws = book.active
    ws.append(['등록번호', '성명', '처방일자', '나\n이', '진료과', '진료의', '항목명', 'Hb', None,
               '만성빈혈', None, None, None, '수술/시술 관련 수혈', None, '기타', None])
    ws.append([None, None, None, None, None, None, None, '검사일자', '결과',
               2.1, 2.2, '2.2.5', '2.2.6', 3.1, 3.2, 5.1, '사유'])
    rows = [  # 처방일자, 나이, 진료과, 항목명, Hb, 2.1, 2.2, 2.2.5, 2.2.6, 3.1, 3.2
        ['2026-09-01', 70, 'MH', 'RBC', 6.5, 1, 0, 0, 0, 0, 0],   # 기준일치
        ['2026-09-02', 70, 'OS', 'RBC', 8, 1, 0, 0, 0, 0, 0],     # 기준일치(대체기준) · 체크리스트 불일치
        ['2026-09-03', 40, 'OS', 'RBC', 7.5, 0, 0, 0, 0, 1, 0],   # 추가확인
        ['2026-09-04', 30, 'OS', 'RBC', 11, 1, 0, 0, 0, 0, 0],    # 기준불일치 후보
        ['2026-09-05', 30, 'OS', 'RBC', None, 1, 0, 0, 0, 0, 0],  # 자료부족
        ['2026-09-06', 30, 'OS', 'FFP', 6, 1, 0, 0, 0, 0, 0],     # 분석대상 제외
        ['2026-10-01', 30, 'OS', 'RBC', 6, 1, 0, 0, 0, 0, 0],     # 기준일치 (10월)
    ]
    for date, age, dept, item, hb, *codes in rows:
        ws.append(['REG-SECRET-0001', '가상성명홍길동', date, age, dept, '가상진료의김', item,
                   date, hb, *codes, 0, ''])
    buf = BytesIO()
    book.save(buf)
    return buf.getvalue()


def screen_text(app):
    """화면에 보이는 글자를 모두 모읍니다."""
    parts = []
    groups = [app.markdown, app.caption, app.text, app.success, app.info, app.warning, app.error,
              app.metric, app.button, app.selectbox, app.toggle, app.expander, app.multiselect, app.text_input]
    for group in groups:
        for element in group:
            for attr in ('label', 'value', 'options'):
                try:
                    parts.append(str(getattr(element, attr)))
                except Exception:
                    pass
    for frame in app.dataframe:
        parts.append(frame.value.to_string())
    return '\n'.join(parts)


class DemoScreenTests(unittest.TestCase):
    def assertNoSecrets(self, text):
        for secret in SECRETS:
            self.assertNotIn(secret, text)

    def test_same_results_as_original_screen(self):
        import app
        import app_demo
        data = hospital_workbook()
        original, original_details, original_warnings, _ = app.analyze_upload(data, 0, 0)
        demo, demo_details, demo_warnings = app_demo.analyze(data, 0, 0)
        pd.testing.assert_frame_equal(original, demo)
        self.assertEqual(original_details, demo_details)
        self.assertEqual(original_warnings, demo_warnings)
        self.assertEqual(demo['수혈 적정성 자동검토'].value_counts().to_dict(),
                         {'기준일치': 3, '추가확인': 1, '기준불일치 후보': 1, '자료부족': 1, '분석대상 제외': 1})
        self.assertNoSecrets(demo.to_string() + str(demo_details))
        self.assertFalse({'성명', '등록번호', '진료의'} & set(demo.columns))

    def test_steps_without_upload(self):
        from streamlit.testing.v1 import AppTest
        with patch('streamlit.file_uploader', return_value=None):
            app = AppTest.from_file(DEMO).run(timeout=30)
            self.assertFalse(app.exception)
            self.assertFalse(app.error)
            self.assertEqual(len(app.sidebar.children), 0)
            app.button(key='nav_1').click().run()
            self.assertFalse(app.exception)
            self.assertTrue(any('먼저' in item.value for item in app.info))

    def test_demo_flow_and_no_personal_data(self):
        from streamlit.testing.v1 import AppTest
        from export_utils import export_excel
        uploads = {'main': BytesIO(hospital_workbook()), 'final': None}

        def uploader(label, **kw):
            key = kw.get('key', '')
            if key == 'main_upload':
                return uploads['main']
            if key.startswith('final_upload_'):
                return uploads['final']
            return None

        with patch('streamlit.file_uploader', side_effect=uploader):
            # ① 업로드 → ② 자동 분류로 바로 이동
            app = AppTest.from_file(DEMO).run(timeout=30)
            self.assertFalse(app.exception)
            self.assertFalse(app.error)
            self.assertEqual(app.session_state['step'], 1)
            self.assertEqual(len(app.session_state['results']), 7)
            self.assertEqual(list(app.dataframe[0].value.columns), BASE)
            texts = [screen_text(app)]
            for name in ['기준일치', '추가확인', '기준불일치 후보', '자료부족']:
                self.assertIn(name, texts[0])
            app.toggle(key='show_all_columns').set_value(True).run()
            self.assertFalse(app.error)
            self.assertGreater(len(app.dataframe[0].value.columns), len(BASE))
            texts.append(screen_text(app))

            # ③ 최종판정 Excel 재업로드 → 미리 보기 → 반영
            app.button(key='nav_2').click().run()
            self.assertFalse(app.exception)
            self.assertFalse(app.error)
            results = app.session_state['results']
            book = load_workbook(BytesIO(export_excel(results)))
            sheet = book['분석결과']
            columns = {cell.value: cell.column for cell in sheet[1]}
            for row in range(2, sheet.max_row + 1):
                case_id = sheet.cell(row, columns['Case_ID']).value
                if case_id in ('CASE-000004', 'CASE-000007'):
                    sheet.cell(row, columns['담당자 최종판정'], '부적정' if case_id == 'CASE-000004' else '적정')
                    sheet.cell(row, columns['담당자 메모'], '가상 메모')
            edited = BytesIO()
            book.save(edited)
            uploads['final'] = BytesIO(edited.getvalue())
            app.run()
            self.assertFalse(app.error)
            preview = app.dataframe[0].value
            self.assertEqual(list(preview['Case ID']), ['CASE-000004', 'CASE-000007'])
            self.assertEqual(list(preview['새 최종판정']), ['부적정', '적정'])
            texts.append(screen_text(app))
            app.button(key='apply_finals').click().run()
            self.assertFalse(app.exception)
            self.assertFalse(app.error)
            results = app.session_state['results'].set_index('Case_ID')
            self.assertEqual(results.loc['CASE-000007', '담당자 최종판정'], '적정')
            self.assertEqual(results.loc['CASE-000004', '담당자 최종판정'], '부적정')
            self.assertEqual(results.loc['CASE-000001', '담당자 최종판정'], '미검토')
            self.assertTrue(any('2건을 반영' in item.value for item in app.success))
            texts.append(screen_text(app))

            # ④ 월간 보고 (기본: 가장 최근 달 2026-10)
            app.button(key='nav_3').click().run()
            self.assertFalse(app.exception)
            self.assertFalse(app.error)
            metrics = {item.label: item.value for item in app.metric}
            self.assertEqual(metrics['수혈 건수'], '1건')
            self.assertEqual(metrics['최종 적정'], '1건')
            self.assertEqual(metrics['최종 적정률'], '100.0%')
            texts.append(screen_text(app))
        self.assertNoSecrets('\n'.join(texts))


if __name__ == '__main__':
    unittest.main()
