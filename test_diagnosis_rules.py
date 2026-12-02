"""질환(진단) 기준 검증: 진단코드 우선, 진단명 보조, 진단 없으면 기존 진료과 기준과 동일."""
import importlib.util
import random
import unittest
from io import BytesIO
from pathlib import Path
from unittest.mock import patch

import pandas as pd

from config import DEPARTMENTS, DEPARTMENT_EXTRA, DIAGNOSIS_RULES, CODES
from excel_parser import kcd_codes, parse_frame, read_excel
from rule_engine import analyze_case, evaluate_rule, kcd_in

ROOT = Path(__file__).resolve().parents[1]
MATCH = {'2.2.1': 'I50.0', '2.2.2': 'I63.9', '2.2.3': 'I70.2', '2.2.4': 'J44.1', '2.2.7': 'C16.9'}
SECRETS = ['VIRT-', '가상환자', '가상의']


def sample_module():
    spec = importlib.util.spec_from_file_location('make_diagnosis_sample', ROOT / 'tools' / 'make_diagnosis_sample.py')
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


def sample_bytes(n=500):
    buffer = BytesIO()
    sample_module().build_workbook(n).save(buffer)
    return buffer.getvalue()


class DiagnosisCodeTests(unittest.TestCase):
    def test_code_normalization(self):
        self.assertEqual(kcd_codes('I21.9'), ['I21.9'])
        self.assertEqual(kcd_codes('I219'), ['I21.9'])
        self.assertEqual(kcd_codes('i21.9'), ['I21.9'])
        self.assertEqual(kcd_codes('I21.9, E11.9'), ['I21.9', 'E11.9'])
        self.assertEqual(kcd_codes('I21.9 급성 심근경색'), ['I21.9'])
        self.assertEqual(kcd_codes('J80; C16.9\nI50.0'), ['J80', 'C16.9', 'I50.0'])
        for text in ['', None, '-', '심부전', 'Hb 7 미만', 'B형 간염', 'HbA1c 8']:
            self.assertEqual(kcd_codes(text), [], text)

    def test_code_ranges(self):
        self.assertTrue(kcd_in('I21.9', 'I20-I25'))
        self.assertTrue(kcd_in('I25', 'I20-I25'))
        self.assertFalse(kcd_in('I19.9', 'I20-I25'))
        self.assertFalse(kcd_in('I26.0', 'I20-I25'))
        self.assertTrue(kcd_in('G45.9', 'G45'))
        self.assertFalse(kcd_in('G46.0', 'G45'))
        self.assertTrue(kcd_in('Z51.1', 'Z51.1'))
        self.assertFalse(kcd_in('Z51.2', 'Z51.1'))
        self.assertTrue(kcd_in('C97', 'C00-C97'))
        self.assertFalse(kcd_in('D00.0', 'C00-C97'))
        self.assertTrue(kcd_in('C99', 'C00-D09') and kcd_in('D05.1', 'C00-D09'))


class DiagnosisRuleTests(unittest.TestCase):
    def case(self, code, hb=8, dept='OS', dx_code='', dx_name='', age=70):
        return evaluate_rule(code, {'Hb': hb, 'Age': age, '진료과': dept, '진단코드': dx_code, '진단명': dx_name})

    def test_each_indication_by_diagnosis_code(self):
        for code, dx in MATCH.items():
            legacy = DEPARTMENTS[code]
            with self.subTest(code=code):
                # 진단코드가 맞으면 진료과와 상관없이 기준일치
                result = self.case(code, dept='OS', dx_code=dx)
                self.assertEqual(result['평가결과'], '기준일치')
                self.assertIn(dx, result['판단근거'])
                self.assertIn(DIAGNOSIS_RULES[code]['name'], result['판단근거'])
                # Hb 범위 밖이면 진단이 맞아도 불일치
                for hb in (6.9, 10.1):
                    self.assertEqual(self.case(code, hb=hb, dept=legacy, dx_code=dx)['평가결과'], '불일치')
                self.assertEqual(self.case(code, hb=None, dx_code=dx)['평가결과'], '자료부족')
                # 진단은 다른데 진료과는 맞으면 추가확인, 진료과도 다르면 불일치
                conflict = self.case(code, dept=legacy, dx_code='E11.9')
                self.assertEqual((conflict['평가결과'], conflict['추가확인사항']), ('추가확인', '진단 확인 필요'))
                self.assertEqual(self.case(code, dept='OS', dx_code='E11.9')['평가결과'], '불일치')
                # 진단 정보가 없으면 기존 진료과 기준 그대로
                self.assertEqual(self.case(code, dept=legacy)['평가결과'], '기준일치')
                self.assertEqual(self.case(code, dept='OS')['평가결과'], '불일치')
                self.assertEqual(self.case(code, dept='')['평가결과'], '자료부족')

    def test_extra_departments_still_count(self):
        for code, extras in DEPARTMENT_EXTRA.items():
            for dept in extras:
                self.assertEqual(self.case(code, dept=dept)['평가결과'], '기준일치')
                self.assertEqual(self.case(code, dept=dept, dx_code='E11.9')['평가결과'], '추가확인')

    def test_diagnosis_name_is_supporting_evidence_only(self):
        # 키워드 + 진료과 일치 → 기준일치 / 키워드만 → 추가확인(진단코드 확인 필요)
        self.assertEqual(self.case('2.2.1', dept='MC', dx_name='울혈성 심부전')['평가결과'], '기준일치')
        only_name = self.case('2.2.1', dept='OS', dx_name='심부전 의심')
        self.assertEqual((only_name['평가결과'], only_name['추가확인사항']), ('추가확인', '진단코드 확인 필요'))
        self.assertEqual(self.case('2.2.1', dept='', dx_name='심부전')['평가결과'], '추가확인')
        # 키워드 없음 → 진료과가 맞으면 추가확인, 다르면 불일치, 진료과 없으면 자료부족
        self.assertEqual(self.case('2.2.1', dept='MC', dx_name='무릎 관절증')['평가결과'], '추가확인')
        self.assertEqual(self.case('2.2.1', dept='OS', dx_name='무릎 관절증')['평가결과'], '불일치')
        self.assertEqual(self.case('2.2.1', dept='', dx_name='무릎 관절증')['평가결과'], '자료부족')
        # 띄어쓰기가 달라도 키워드로 인정, 질환군 이름(예: 항암치료, 중증폐질환)도 인정
        self.assertEqual(self.case('2.2.2', dept='OS', dx_name='일과성허혈 발작')['평가결과'], '추가확인')
        self.assertEqual(self.case('2.2.7', dept='MH', dx_name='항암치료')['평가결과'], '기준일치')
        self.assertEqual(self.case('2.2.4', dept='MP', dx_name='중증폐질환')['평가결과'], '기준일치')
        # 진단명 글자는 판단근거에 그대로 옮기지 않습니다(자유입력 노출 방지).
        self.assertNotIn('무릎 관절증', self.case('2.2.1', dept='MC', dx_name='무릎 관절증')['판단근거'])

    def test_code_in_name_column_and_multiple_codes(self):
        self.assertEqual(self.case('2.2.1', dept='OS', dx_name='I50.0 울혈성 심부전')['평가결과'], '기준일치')
        for text in ['E11.9, I50.0', 'I500', 'i50.0', 'I50.0 울혈성 심부전', 'E11.9;I25.1']:
            self.assertEqual(self.case('2.2.1', dept='OS', dx_code=text)['평가결과'], '기준일치', text)
        # 진단코드가 있으면 진단명 키워드보다 코드가 우선
        self.assertEqual(self.case('2.2.1', dept='OS', dx_code='E11.9', dx_name='심부전')['평가결과'], '불일치')

    def test_other_rules_unchanged_by_diagnosis(self):
        # 3.2 수술 질환은 진료과 기준 유지
        self.assertEqual(self.case('3.2', dept='GS', dx_code='I21.9')['평가결과'], '불일치')
        self.assertEqual(self.case('3.2', dept='MC', dx_code='E11.9')['평가결과'], '기준일치')
        # 진단과 무관한 적응증
        self.assertEqual(self.case('2.1', hb=6.5, dx_code='E11.9')['평가결과'], '기준일치')
        self.assertEqual(self.case('2.2.5', age=70, dx_code='E11.9')['평가결과'], '기준일치')
        self.assertEqual(self.case('2.2.6', age=0, dx_code='C16.9')['평가결과'], '추가확인')
        self.assertEqual(self.case('2.2.8', dx_code='E11.9')['평가결과'], '기준일치')

    def test_no_diagnosis_is_identical_to_department_rule(self):
        rng = random.Random(7)
        depts = ['MC', 'CS', 'NR', 'NS', 'GS', 'MP', 'MH', 'OS', 'mc', ' ns ', '']
        for _ in range(400):
            codes = rng.sample(CODES + ['9.9'], rng.randint(0, 3))
            case = {'codes': codes, 'Hb': rng.choice([None, 5.5, 6.9, 7, 8.4, 10, 10.2, 12]),
                    'Age': rng.choice([None, 0, 1, 40, 65, 80]), '진료과': rng.choice(depts),
                    '기타사유': rng.choice(['', 'Hb 저하', '기타']), 'RBC': rng.random() > 0.1}
            plain = analyze_case(dict(case))
            blank = analyze_case(dict(case, 진단코드='', 진단명=''))
            self.assertEqual(plain, blank)
            self.assertNotIn('진단', plain[0]['판단근거'])
            self.assertTrue(all('진단' not in d['입력값'] for d in plain[1]))

    def test_alternative_search_uses_diagnosis(self):
        base = {'codes': ['2.1'], 'Hb': 8, 'Age': 30, '진료과': 'OS', 'RBC': True}
        result, details = analyze_case(dict(base, 진단코드='I50.0'))
        self.assertEqual(result['수혈 적정성 자동검토'], '기준일치')
        self.assertEqual(result['체크리스트 일치성'], '불일치')
        self.assertIn('2.2.1', result['실제 일치 기준'])
        self.assertEqual(result['진단코드'], 'I50.0')
        self.assertTrue(any(d['구분'] == '대체검색' and d['Rule ID'] == '2.2.1' and d['평가결과'] == '기준일치' for d in details))
        self.assertEqual(analyze_case(base)[0]['수혈 적정성 자동검토'], '기준불일치 후보')


class DiagnosisExcelTests(unittest.TestCase):
    def test_single_header_columns(self):
        records, warnings, mapping = parse_frame(pd.DataFrame([
            {'항목명': 'RBC', 'Hb': 8, '나이': 50, '진료과': 'GS', '선택코드': '2.2.7', '주진단코드': 'c169', '주진단명': '위암'}]))
        self.assertFalse(warnings)
        self.assertIn('진단코드', mapping)
        self.assertIn('진단명', mapping)
        result, _ = analyze_case(records[0])
        self.assertEqual((result['진단코드'], result['진단명']), ('C16.9', '위암'))
        self.assertEqual(result['수혈 적정성 자동검토'], '기준일치')

    def test_hospital_sample_500(self):
        from export_utils import export_excel, import_reviews
        records, warnings, mapping = read_excel(sample_bytes(), 0, 0)
        self.assertEqual(len(records), 500)
        self.assertFalse(warnings)
        self.assertTrue({'진단코드', '진단명'} <= set(mapping))
        rows, details = [], {}
        for record in records:
            row, detail = analyze_case(record)
            rows.append(row)
            details[record['Case_ID']] = detail
        frame = pd.DataFrame(rows)
        text = frame.to_string() + str(details)
        for secret in SECRETS:
            self.assertNotIn(secret, text)
        reasons = frame['판단근거']
        self.assertTrue(reasons.str.contains('진단코드 .+ → ').any())          # 진단코드로 기준일치
        self.assertTrue(frame['추가확인사항'].str.contains('진단 확인 필요').any())  # 진단·진료과 충돌
        self.assertTrue(frame['추가확인사항'].str.contains('진단코드 확인 필요').any())  # 진단명만
        self.assertTrue((frame['진단코드'].eq('') & frame['진단명'].eq('')).any())    # 진단 없음
        self.assertEqual(set(frame['수혈 적정성 자동검토']), {'기준일치', '추가확인', '기준불일치 후보', '자료부족', '분석대상 제외'})
        # 결과 Excel 형식은 그대로라 내려받은 파일을 다시 올려도 바뀐 사례가 없어야 합니다.
        from openpyxl import load_workbook
        exported = export_excel(frame, details)
        self.assertTrue(import_reviews(exported, frame).empty)
        workbook_text = str([list(sheet.values) for sheet in load_workbook(BytesIO(exported))])
        for secret in SECRETS:
            self.assertNotIn(secret, workbook_text)

    def test_sample_is_reproducible(self):
        self.assertEqual(read_excel(sample_bytes(60), 0, 0)[0], read_excel(sample_bytes(60), 0, 0)[0])

    def test_screens_with_diagnosis_sample(self):
        from streamlit.testing.v1 import AppTest
        data = sample_bytes()
        with patch('streamlit.file_uploader', side_effect=lambda label, **kw: BytesIO(data) if kw.get('key', '') in ('main_upload_원본 Excel 분석', 'main_upload') else None):
            app = AppTest.from_file(str(ROOT / 'app.py')).run(timeout=60)
            self.assertFalse(app.exception)
            self.assertFalse(app.error)
            self.assertTrue(any('진단 열을 찾았습니다' in c.value for c in app.caption))
            self.assertEqual(len(app.session_state['results']), 500)
            demo = AppTest.from_file(str(ROOT / 'demo' / 'app_demo.py')).run(timeout=60)
            self.assertFalse(demo.exception)
            self.assertFalse(demo.error)
            self.assertIn('진단코드', list(demo.dataframe[0].value.columns))
            self.assertTrue(any('진단 기준으로 판정' in m.value for m in demo.markdown))


if __name__ == '__main__':
    unittest.main()
