"""진단 기준 시험용 가상 수혈환자리스트(병원 양식, 500명)를 만듭니다.

실행: .venv\\Scripts\\python.exe tools\\make_diagnosis_sample.py
결과: T-SAFE_Lite_병원양식_진단샘플_500건.xlsx (t-safe-lite 폴더)

- 병원 양식과 같은 2줄 머리글에 '주진단코드', '주진단명' 열을 더했습니다.
- 성명·등록번호·진료의는 모두 가상 값입니다(실제 환자 정보 없음).
- seed가 같으면 항상 같은 내용이 만들어집니다.
- 진단 기준을 시험할 수 있게 다음 경우를 골고루 넣었습니다.
  진단코드 일치 / 진단은 맞지만 진료과가 다름 / 진단은 다르지만 진료과는 맞음 / 둘 다 다름 /
  진단명만 있음 / 진단 없음 / 코드 표기 변형(I500, i50.0, 'E11.9, I50.0', 'I50.0 울혈성 심부전')
"""
import random
from datetime import datetime, timedelta
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill

ROOT = Path(__file__).resolve().parents[1]
OUTPUT = ROOT / 'T-SAFE_Lite_병원양식_진단샘플_500건.xlsx'
SEED = 20261123

INDICATIONS = ['1.1', '1.2', '2.1', '2.2', '2.2.1', '2.2.2', '2.2.3', '2.2.4', '2.2.5', '2.2.6', '2.2.7', '2.2.8',
               '3.1', '3.2', '3.3', '4.1', '4.2', '4.3', '5.1']
LABS = ['Hb', 'Platelet\nCount', 'APTT', 'AST', 'ALT', 'LDH']
GROUPS = [('급성실혈', ['1.1', '1.2']),
          ('만성빈혈', ['2.1', '2.2', '2.2.1', '2.2.2', '2.2.3', '2.2.4', '2.2.5', '2.2.6', '2.2.7', '2.2.8']),
          ('수술/시술 관련 수혈', ['3.1', '3.2', '3.3']),
          ('이식 전 혈액 예치', ['4.1', '4.2', '4.3'])]
SINGLE = ['등록번호', '성명', '처방일자', '나\n이', '구분', '진료과', '진료의', '처방일시', '혈액제제\n항목코드',
          '항목명', '처방수량', '실시수량']

# 가상 진단 예시 (KCD 코드, 진단명)
DX = {
    'cardio': [('I21.9', '급성 심근경색증'), ('I20.0', '불안정 협심증'), ('I25.1', '죽상경화성 심장병'),
               ('I50.0', '울혈성 심부전'), ('I48.9', '심방세동'), ('I35.0', '대동맥판 협착')],
    'cerebro': [('I63.9', '뇌경색증'), ('I61.9', '뇌내출혈'), ('I60.9', '지주막하출혈'), ('G45.9', '일과성 뇌허혈발작')],
    'peripheral': [('I70.2', '사지 동맥의 죽상경화증'), ('I71.4', '복부 대동맥류'), ('I73.9', '말초혈관 질환')],
    'lung': [('J44.1', '만성폐쇄성폐질환 급성 악화'), ('J96.0', '급성 호흡부전'), ('J84.1', '간질성 폐질환'),
             ('J80', '급성 호흡곤란 증후군')],
    'cancer': [('C16.9', '위암'), ('C34.9', '폐암'), ('C18.9', '결장암'), ('C22.0', '간세포암'), ('C50.9', '유방암'),
               ('C92.0', '급성 골수성 백혈병'), ('C83.3', '미만성 거대 B세포 림프종')],
    'other': [('E11.9', '제2형 당뇨병'), ('N18.5', '만성 신장병 5기'), ('K92.2', '위장관 출혈'), ('D64.9', '빈혈'),
              ('S72.0', '대퇴골 경부 골절'), ('K70.3', '알코올성 간경화'), ('O72.1', '분만 후 출혈'),
              ('M17.1', '무릎 관절증'), ('A41.9', '패혈증')],
}
GROUP_OF = {'2.2.1': 'cardio', '2.2.2': 'cerebro', '2.2.3': 'peripheral', '2.2.4': 'lung', '2.2.7': 'cancer'}
LEGACY_DEPT = {'2.2.1': ['MC', 'CS'], '2.2.2': ['NR', 'NS'], '2.2.3': ['GS'], '2.2.4': ['MP'], '2.2.7': ['MH']}
OTHER_DEPT = {'2.2.1': ['MN', 'EM', 'MG'], '2.2.2': ['EM', 'MH', 'MN'], '2.2.3': ['MC', 'CS', 'MN'],
              '2.2.4': ['MH', 'EM', 'MI'], '2.2.7': ['GS', 'MG', 'MP', 'UR', 'OB']}
NAME_ONLY = {'2.2.1': ['심부전 의심', '협심증 추정'], '2.2.2': ['뇌경색 후유증', '뇌출혈 수술 후'],
             '2.2.3': ['말초동맥 폐쇄', '대동맥류 의심'], '2.2.4': ['호흡부전', '만성폐쇄성 폐질환 의심'],
             '2.2.7': ['폐암 (조직검사 중)', '림프종 의심']}
ALL_DEPTS = ['OS', 'GS', 'MG', 'MN', 'EM', 'OB', 'UR', 'MC', 'MP', 'MH', 'NR', 'NS', 'CS', 'MI']
RBC_ITEMS = ['Packed RBC', 'Packed RBC', 'RBC', 'PRBC', 'Leukocyte Poor Packed RBC']
OTHER_ITEMS = ['FFP', 'Platelet Concentrate', 'Cryoprecipitate']
SURGERY = ['수술 예정', '수술 중', '수술 후', '수술 없음', '수술 여부 확인 필요']

# 500명 기준 경우별 인원 (합계 500)
PLAN = [('2.2-disease', 220), ('2.1', 90), ('2.1-alt', 10), ('2.2-parent', 10), ('2.2.5', 30), ('2.2.6', 5),
        ('2.2.8', 10), ('3.1', 20), ('3.2', 15), ('3.3', 10), ('bleeding', 20), ('transplant', 8), ('5.1', 12),
        ('no-hb', 10), ('no-indication', 5), ('non-rbc', 25)]


def hb_value(rng, low, high):
    return round(rng.uniform(low, high), 1)


def random_dx(rng, blank_rate=0.3):
    """질환 적응증과 무관한 사례의 진단(일부는 빈칸)."""
    if rng.random() < blank_rate:
        return '', ''
    group = rng.choice(['other', 'other', 'other', 'cardio', 'cancer', 'lung', 'cerebro'])
    return rng.choice(DX[group])


def disease_row(rng, code):
    """2.2 하위 질환 적응증 사례: 진단·진료과 조합을 여러 경우로 만듭니다."""
    kind = rng.choices(['match', 'match_other_dept', 'mismatch_dept_ok', 'mismatch', 'name_only', 'blank', 'variant'],
                       weights=[55, 15, 8, 5, 7, 5, 5])[0]
    group = DX[GROUP_OF[code]]
    hb = hb_value(rng, 10.1, 11.5) if rng.random() < 0.08 else hb_value(rng, 7.0, 10.0)
    dx_code, dx_name = rng.choice(group)
    if kind == 'match':
        dept = rng.choice(LEGACY_DEPT[code])
    elif kind == 'match_other_dept':
        dept = rng.choice(OTHER_DEPT[code])
    elif kind == 'mismatch_dept_ok':
        dept = rng.choice(LEGACY_DEPT[code])
        dx_code, dx_name = rng.choice(DX['other'])
    elif kind == 'mismatch':
        dept = rng.choice(OTHER_DEPT[code])
        dx_code, dx_name = rng.choice(DX['other'])
    elif kind == 'name_only':
        dept = rng.choice(OTHER_DEPT[code])
        dx_code, dx_name = '', rng.choice(NAME_ONLY[code])
    elif kind == 'blank':
        dept = rng.choice(LEGACY_DEPT[code] + OTHER_DEPT[code])
        dx_code, dx_name = '', ''
    else:  # 코드 표기 변형
        dept = rng.choice(OTHER_DEPT[code])
        other_code = rng.choice(DX['other'])[0]
        dx_code = rng.choice([dx_code.replace('.', ''), dx_code.lower(), f'{other_code}, {dx_code}', f'{dx_code} {dx_name}'])
        dx_name = ''
    codes = ['2.2', code] if rng.random() < 0.5 else [code]
    return dict(codes=codes, hb=hb, dept=dept, age=rng.randint(30, 90), dx_code=dx_code, dx_name=dx_name)


def make_row(rng, kind):
    """경우(kind)별 한 사례를 만듭니다."""
    row = dict(codes=[], hb=hb_value(rng, 7.0, 10.0), dept=rng.choice(ALL_DEPTS), age=rng.randint(20, 90),
               item=rng.choice(RBC_ITEMS), reason='', surgery='')
    row['dx_code'], row['dx_name'] = random_dx(rng)
    if kind == '2.2-disease':
        row.update(disease_row(rng, rng.choices(list(GROUP_OF), weights=[55, 35, 25, 35, 70])[0]))
    elif kind == '2.1':
        row.update(codes=['2.1'], hb=hb_value(rng, 5.0, 6.9))
    elif kind == '2.1-alt':  # 2.1을 선택했지만 Hb ≥ 7 → 대체기준 검색 대상
        group = rng.choice(['cardio', 'cancer', 'other'])
        row.update(codes=['2.1'], hb=hb_value(rng, 7.5, 9.5), age=rng.randint(30, 60),
                   dept=rng.choice(['OS', 'MG', 'EM', 'UR']))
        row['dx_code'], row['dx_name'] = rng.choice(DX[group])
    elif kind == '2.2-parent':
        row.update(codes=['2.2'])
    elif kind == '2.2.5':
        row.update(codes=rng.choice([['2.2', '2.2.5'], ['2.2.5']]), age=rng.randint(65, 92))
    elif kind == '2.2.6':
        row.update(codes=['2.2.6'], age=0, dept='PD')
    elif kind == '2.2.8':
        row.update(codes=['2.2.8'])
    elif kind == '3.1':
        row.update(codes=['3.1'], hb=hb_value(rng, 6.0, 9.0), surgery=rng.choice(SURGERY))
    elif kind == '3.2':
        row.update(codes=['3.2'], hb=hb_value(rng, 8.0, 9.5), dept=rng.choice(['MC', 'MP', 'NR', 'NS', 'CS', 'GS', 'OS']),
                   surgery=rng.choice(SURGERY))
    elif kind == '3.3':
        row.update(codes=['3.3'], hb=hb_value(rng, 6.0, 9.5), surgery='수술 중')
    elif kind == 'bleeding':
        row.update(codes=[rng.choice(['1.1', '1.2'])], hb=hb_value(rng, 5.5, 9.5), dept=rng.choice(['EM', 'GS', 'MG', 'OB']))
    elif kind == 'transplant':
        row.update(codes=[rng.choice(['4.1', '4.2', '4.3'])], dept=rng.choice(['GS', 'MN', 'MH']))
    elif kind == '5.1':
        if rng.random() < 0.5:
            row.update(codes=['5.1'], hb=hb_value(rng, 5.5, 7.0), reason=rng.choice(['Hb 저하', 'Hb 7 이하']))
        else:
            row.update(codes=['5.1'], reason='기타 임상적 사유')
    elif kind == 'no-hb':
        row.update(codes=[rng.choice(['2.1', '2.2.1', '2.2.7'])], hb=None)
    elif kind == 'no-indication':
        row.update(codes=[])
    elif kind == 'non-rbc':
        row.update(codes=[rng.choice(['1.1', '2.1', '3.3'])], item=rng.choice(OTHER_ITEMS))
    return row


def scaled_plan(n):
    """500명 기준 인원표를 n명에 맞춥니다."""
    counts = [(kind, max(1, round(count * n / 500))) for kind, count in PLAN]
    diff = n - sum(c for _, c in counts)
    kind, count = counts[0]
    counts[0] = (kind, count + diff)
    return counts


def build_workbook(n=500, seed=SEED):
    """가상 샘플 Workbook을 만들어 돌려줍니다(파일 저장은 하지 않음)."""
    rng = random.Random(seed)
    rows = [make_row(rng, kind) for kind, count in scaled_plan(n) for _ in range(count)]
    rng.shuffle(rows)
    start = datetime(2026, 11, 1, 8, 0)
    times = sorted(start + timedelta(minutes=rng.randint(0, 29 * 24 * 60)) for _ in rows)

    book = Workbook()
    ws = book.active
    ws.title = '가상 수혈환자리스트'
    top, bottom = [None], [None]
    top += SINGLE
    bottom += [None] * len(SINGLE)
    for lab in LABS:
        top += [lab, None]
        bottom += ['검사일자', '결과']
    for name, codes in GROUPS:
        top += [name] + [None] * (len(codes) - 1)
        bottom += codes
    top += ['기타', None, '수술상황', '주진단코드', '주진단명']
    bottom += ['5.1', '사유', None, None, None]
    ws.append(top)
    ws.append(bottom)
    # 2줄 머리글 병합(병원 양식과 같은 모양)
    col = 2
    for _ in SINGLE:
        ws.merge_cells(start_row=1, start_column=col, end_row=2, end_column=col)
        col += 1
    for _ in LABS:
        ws.merge_cells(start_row=1, start_column=col, end_row=1, end_column=col + 1)
        col += 2
    for _, codes in GROUPS:
        ws.merge_cells(start_row=1, start_column=col, end_row=1, end_column=col + len(codes) - 1)
        col += len(codes)
    ws.merge_cells(start_row=1, start_column=col, end_row=1, end_column=col + 1)
    col += 2
    for _ in range(3):
        ws.merge_cells(start_row=1, start_column=col, end_row=2, end_column=col)
        col += 1

    for i, (row, when) in enumerate(zip(rows, times), 1):
        rbc = row['item'] in RBC_ITEMS
        test_time = when.replace(hour=6, minute=0) if when.hour >= 6 else when - timedelta(hours=2)
        values = [None, f'VIRT-{i:04d}', f'가상환자{i:03d}', when.replace(hour=0, minute=0), row['age'],
                  rng.choices(['입원', '외래', '응급'], weights=[70, 15, 15])[0], row['dept'], f'가상의{"ABCDEFGH"[i % 8]}',
                  when, 'TEST-RBC' if rbc else 'TEST-ETC', row['item'], rng.choice([1, 1, 2]), None]
        values[-1] = values[-2]
        values += [test_time if row['hb'] is not None else None, row['hb']]
        platelet = rng.randint(40, 350) if rng.random() < 0.6 else None
        values += [test_time if platelet else None, platelet]
        values += [None, None] * 4  # APTT, AST, ALT, LDH (비움)
        for _, codes in GROUPS:
            values += [1 if code in row['codes'] else 0 for code in codes]
        values += [1 if '5.1' in row['codes'] else 0, row['reason'] or None, row['surgery'] or None,
                   row['dx_code'] or None, row['dx_name'] or None]
        ws.append(values)

    head_fill = PatternFill('solid', fgColor='E8EDF4')
    for r in (1, 2):
        for cell in ws[r]:
            cell.font = Font(bold=True)
            cell.fill = head_fill
            cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    for r in range(3, ws.max_row + 1):
        for c in (4, 9, 14, 16):
            ws.cell(r, c).number_format = 'yyyy-mm-dd' if c == 4 else 'yyyy-mm-dd hh:mm'
    widths = {'B': 12, 'C': 12, 'D': 12, 'I': 17, 'K': 22, 'AU': 18, 'AV': 26}
    for letter, width in widths.items():
        ws.column_dimensions[letter].width = width
    ws.freeze_panes = 'B3'
    return book


if __name__ == '__main__':
    build_workbook().save(OUTPUT)
    print(f'저장: {OUTPUT}')
