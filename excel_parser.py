"""원본을 저장/수정하지 않고 허용된 컬럼만 추출합니다."""
import math
import re
from io import BytesIO
import pandas as pd
from config import ALIASES, CODES


def clean(value):
    return '' if value is None or pd.isna(value) else str(value).strip()


def number(value):
    try:
        result = float(clean(value))
        return result if math.isfinite(result) else None
    except (ValueError, TypeError):
        return None


def normalize(value):
    return re.sub(r'[\s_()\[\]]', '', str(value)).lower()


def extract_codes(value):
    return re.findall(r'(?<![\d.])\d+\.\d+(?:\.\d+)?(?![\d.])', clean(value))


# 진단코드(KCD/ICD-10): 알파벳 1자 + 숫자 2자리 (+ 세부 1~2자리). 예: I21.9, I219, J80, C16.9
KCD_PATTERN = re.compile(r'(?<![A-Za-z0-9])([A-Za-z])(\d{2})(?:\.?(\d{1,2}))?(?![0-9])')


def kcd_codes(value):
    """칸 안의 진단코드를 찾아 같은 모양으로 정리합니다. 예: 'i219, E11.9 당뇨' → ['I21.9', 'E11.9']"""
    codes = [letter.upper() + major + (f'.{minor}' if minor else '')
             for letter, major, minor in KCD_PATTERN.findall(clean(value))]
    return list(dict.fromkeys(codes))


def selected(value):
    return clean(value).lower() in {'1', '1.0', 'true', 'y', 'yes', 'o', '○', '●', '✓', '✔', '선택', '예', 'v'}


def parse_frame(frame):
    mapping, warnings = {}, []
    for target, aliases in ALIASES.items():
        hits = [col for col in frame.columns if normalize(col) in {normalize(a) for a in aliases}]
        if len(hits) == 1:
            mapping[target] = hits[0]
        elif len(hits) > 1:
            warnings.append(f'{target} 컬럼이 여러 개여서 사용하지 않았습니다. 컬럼명을 하나로 정리해 주세요.')
    code_columns = {}
    for col in frame.columns:
        tokens = extract_codes(col)
        if len(tokens) == 1 and tokens[0] in CODES:
            code_columns[col] = tokens[0]
    for key, message in {
        'Hb': 'Excel 파일에서 Hb 결과 컬럼을 찾을 수 없습니다.',
        'Age': '나이 컬럼을 찾을 수 없어 2.2.5 및 2.2.6 판정을 수행할 수 없습니다.',
        '진료과': '진료과 컬럼이 없어 진료과 조건을 평가할 수 없습니다.',
        '혈액제제': '항목명 컬럼이 없어 RBC 여부를 확인할 수 없습니다. 분석대상 제외로 표시합니다.',
    }.items():
        if key not in mapping:
            warnings.append(message)
    if '선택코드' not in mapping and not code_columns:
        warnings.append('적응증 코드 컬럼을 찾을 수 없습니다.')
    records = []
    for _, source in frame.dropna(how='all').iterrows():
        row = {key: clean(source[col]) if col else '' for key, col in ((k, mapping.get(k)) for k in ALIASES)}
        row['Case_ID'] = f'CASE-{len(records)+1:06d}'
        row['Hb'], row['Age'] = number(row['Hb']), number(row['Age'])
        if row['Age'] is not None and (row['Age'] < 0 or not row['Age'].is_integer()):
            row['Age'] = None
        row['진료과'] = row['진료과'].upper().replace(' ', '')
        codes = extract_codes(row.pop('선택코드'))
        codes += [code for col, code in code_columns.items() if selected(source[col])]
        row['codes'] = list(dict.fromkeys(codes))
        row['RBC'] = 'rbc' in row['혈액제제'].lower()
        records.append(row)
    return records, warnings, mapping


def read_excel(data, sheet_name=0, header=0):
    try:
        raw = pd.read_excel(BytesIO(data), sheet_name=sheet_name, header=None, engine='openpyxl')
        if header >= len(raw):
            raise ValueError('머리글 행 없음')
        first = raw.iloc[header]
        # 병원 양식: 첫 줄은 검사/적응증 그룹, 둘째 줄은 결과/개별 코드.
        two_rows = False
        if header + 1 < len(raw):
            second = raw.iloc[header + 1]
            code_count = sum(clean(v) in CODES for v in second)
            two_rows = code_count >= 2 and any(normalize(v) == 'hb' for v in first)
        if two_rows:
            columns, group = [], ''
            for top, bottom in zip(first, second):
                if clean(top):
                    group = clean(top)
                child = clean(bottom)
                if child in CODES:
                    name = child
                elif child:
                    name = f'{group} {child}'
                else:
                    name = clean(top)
                columns.append(name)
            frame = raw.iloc[header + 2:].copy()
            frame.columns = columns
        else:
            frame = raw.iloc[header + 1:].copy()
            frame.columns = [clean(v) for v in first]
        # 완전히 빈 이름의 열은 분석하지 않습니다.
        frame = frame.loc[:, [bool(str(c).strip()) for c in frame.columns]]
    except Exception:
        raise ValueError('Excel 파일을 읽을 수 없습니다. 암호 없는 정상 .xlsx 파일과 머리글 행을 확인해 주세요.') from None
    return parse_frame(frame)
