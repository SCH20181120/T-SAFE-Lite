"""분석 결과만 메모리 내 Excel로 출력합니다."""
from io import BytesIO
import pandas as pd
import hashlib
import json
import numbers
from openpyxl import Workbook
from openpyxl import load_workbook
from openpyxl.styles import Font, Alignment
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from config import FINAL_RESULTS, AUTO_RESULTS, CHECK_RESULTS

SOURCE_FIELDS = ['Case_ID', '처방일자', '처방일시', '진료과', 'Age', '항목코드', '혈액제제', '처방수량', '실시수량', 'Hb 검사일자', 'Hb', '선택 적응증']


def source_token(row):
    values = []
    for field in SOURCE_FIELDS:
        value = row.get(field)
        value = '' if value is None or pd.isna(value) else str(value).strip()
        if field in ['Age', 'Hb', '처방수량', '실시수량'] and value:
            try:
                value = format(float(value), '.15g')
            except ValueError:
                pass
        if field in ['처방일자', '처방일시', 'Hb 검사일자'] and value:
            parsed = pd.to_datetime(value, errors='coerce')
            if pd.notna(parsed):
                value = parsed.isoformat()
        if field == '선택 적응증':
            value = ','.join(sorted(set(v.strip() for v in value.split(',') if v.strip())))
        values.append(value)
    return hashlib.sha256(json.dumps(values, ensure_ascii=False).encode()).hexdigest()

RESULT_COLUMNS = ['Case_ID', '처방일자', '처방일시', '진료과', 'Age', '항목코드', '혈액제제', '처방수량', '실시수량', 'Hb 검사일자', 'Hb', '선택 적응증', '개별 Rule 결과', '실제 일치 기준', '수혈 적정성 자동검토', '체크리스트 일치성', '판단근거', '체크리스트 검토', '추가확인사항', '담당자 최종판정', '담당자 메모']
DETAIL_COLUMNS = ['Case_ID', 'Rule ID', '적응증 코드', '구분', '조건', '입력값', '평가결과', '판단근거', '추가확인사항']


def write_sheet(ws, frame):
    ws.append(list(frame.columns))
    for row in frame.itertuples(index=False, name=None):
        ws.append([None if pd.isna(v) else v for v in row])
    for cell in ws[1]:
        cell.font = Font(bold=True)
    for row in ws.iter_rows():
        for cell in row:
            # 사유/메모 등 외부 문자열이 Excel 수식으로 실행되지 않도록 문자열 지정.
            if isinstance(cell.value, str):
                cell.data_type = 's'
            cell.alignment = Alignment(vertical='top', wrap_text=True)
    ws.freeze_panes = 'A2'
    ws.auto_filter.ref = ws.dimensions
    for index, column in enumerate(ws.columns, 1):
        width = max((sum(2 if ord(c) > 127 else 1 for c in str(cell.value or '')) for cell in column), default=10)
        ws.column_dimensions[get_column_letter(index)].width = min(60, max(14, width + 2))


EDIT_FIELDS = ['담당자 최종판정', '담당자 메모']


def row_token(row):
    def canonical(value):
        if value is None or pd.isna(value):
            return ''
        if isinstance(value, numbers.Number):
            return format(float(value), '.15g')
        return str(value)
    values = [canonical(row.get(k)) for k in RESULT_COLUMNS if k not in EDIT_FIELDS]
    return hashlib.sha256(json.dumps(values, ensure_ascii=False).encode()).hexdigest()


def batch_token(frame):
    return hashlib.sha256(''.join(row_token(row) for _, row in frame.iterrows()).encode()).hexdigest()


def export_excel(frame, details=None, batch_id=None):
    book = Workbook()
    ws = book.active
    ws.title = '분석결과'
    output = frame.reindex(columns=RESULT_COLUMNS).copy()
    output['_검토연결키'] = [row_token(row) for _, row in frame.iterrows()]
    write_sheet(ws, output)
    ws.column_dimensions[get_column_letter(len(output.columns))].hidden = True
    for field in EDIT_FIELDS:
        col = RESULT_COLUMNS.index(field) + 1
        ws.cell(1, col).font = Font(bold=True, color='28569B')
    validation = DataValidation(type='list', formula1='"' + ','.join(FINAL_RESULTS) + '"', allow_blank=False)
    validation.showErrorMessage = True
    validation.error = '목록의 최종판정 중 하나를 선택하세요.'
    ws.add_data_validation(validation)
    col = get_column_letter(RESULT_COLUMNS.index('담당자 최종판정') + 1)
    if len(frame):
        validation.add(f'{col}2:{col}{len(frame)+1}')
    meta = book.create_sheet('_검토정보')
    meta.append(['형식', 'T-SAFE-REVIEW-1'])
    meta.append(['분석연결키', batch_id or batch_token(frame)])
    meta.sheet_state = 'hidden'
    if details is not None:
        ids = set(frame['Case_ID'])
        rows = [dict(d, Case_ID=case_id) for case_id, evaluations in details.items() if case_id in ids for d in evaluations]
        write_sheet(book.create_sheet('Rule 상세'), pd.DataFrame(rows, columns=DETAIL_COLUMNS))
    buffer = BytesIO()
    book.save(buffer)
    return buffer.getvalue()


def import_reviews(data, current, batch_id=None):
    """전 행 검증 후 변경 미리보기만 반환합니다. 오류 시 어떤 행도 반영하지 않습니다."""
    try:
        book = load_workbook(BytesIO(data), data_only=False)
    except Exception:
        raise ValueError('검토 파일을 읽을 수 없습니다. 다운로드한 .xlsx 파일을 사용하세요.') from None
    if '_검토정보' not in book or '분석결과' not in book:
        raise ValueError('재업로드용 연결정보가 없습니다. 현재 프로그램에서 결과를 새로 다운로드하세요.')
    if book['_검토정보']['B1'].value != 'T-SAFE-REVIEW-1':
        raise ValueError('지원하지 않는 검토 파일 형식입니다.')
    ws = book['분석결과']
    headers = [c.value for c in ws[1]]
    required = RESULT_COLUMNS + ['_검토연결키']
    if any(headers.count(name) != 1 for name in required):
        raise ValueError('필요한 컬럼이 없거나 중복됩니다. 다운로드 파일의 컬럼명을 유지하세요.')
    current_rows = {r['Case_ID']: r for _, r in current.iterrows()}
    seen, updates = set(), []
    for cells in ws.iter_rows(min_row=2):
        if all(c.value is None for c in cells):
            continue
        row = {name: cells[headers.index(name)].value for name in required}
        case_id = row['Case_ID']
        if case_id not in current_rows or case_id in seen:
            raise ValueError('Case ID가 중복되거나 현재 분석에 없는 사례가 있습니다. 반영하지 않았습니다.')
        seen.add(case_id)
        original = current_rows[case_id]
        if row['_검토연결키'] != row_token(row):
            raise ValueError('자동검토 또는 원본 분석값이 변경됐습니다. 최종판정과 메모 열만 수정하세요.')
        if source_token(row) != source_token(original):
            raise ValueError('현재 사례와 수정본의 원본 분석값이 다릅니다. 같은 원본을 선택하거나 수정본만 불러오기를 사용하세요.')
        if any(cells[headers.index(name)].data_type == 'f' for name in EDIT_FIELDS):
            raise ValueError('최종판정과 메모에는 수식 대신 일반 텍스트를 입력하세요.')
        final = str(row['담당자 최종판정'] or '').strip()
        if final not in FINAL_RESULTS:
            raise ValueError('허용되지 않은 최종판정 또는 빈칸이 있습니다. 미검토/적정/부적정/판단보류/추가자료 확인 중 선택하세요.')
        memo = str(row['담당자 메모'] or '')
        if final != original['담당자 최종판정'] or memo != str(original['담당자 메모'] or ''):
            updates.append({'Case_ID': case_id, '기존 최종판정': original['담당자 최종판정'],
                '담당자 최종판정': final, '기존 메모': original['담당자 메모'], '담당자 메모': memo})
    if not seen:
        raise ValueError('반영할 사례 행이 없습니다.')
    return pd.DataFrame(updates, columns=['Case_ID', '기존 최종판정', *EDIT_FIELDS[:1], '기존 메모', '담당자 메모'])


def restore_review_file(data):
    """저장된 분석 스냅샷을 복원합니다. 원본이 없으므로 의료 Rule을 재평가하지 않습니다."""
    try:
        book = load_workbook(BytesIO(data), data_only=False)
    except Exception:
        raise ValueError('수정본을 읽을 수 없습니다. 프로그램에서 다운로드한 결과 Excel을 선택하세요.') from None
    if '분석결과' not in book or '_검토정보' not in book:
        raise ValueError('프로그램에서 다운로드한 검토 결과 파일이 아닙니다. 분석결과 시트와 연결정보가 필요합니다.')
    ws = book['분석결과']
    headers = [c.value for c in ws[1]]
    if any(headers.count(name) != 1 for name in RESULT_COLUMNS + ['_검토연결키']):
        raise ValueError('수정본의 필수 컬럼이 없거나 중복됩니다.')
    rows = []
    for cells in ws.iter_rows(min_row=2):
        if all(c.value is None for c in cells):
            continue
        if any(cells[headers.index(name)].data_type == 'f' for name in RESULT_COLUMNS):
            raise ValueError('결과 파일에는 수식 대신 저장된 값이 필요합니다.')
        row = {name: cells[headers.index(name)].value for name in RESULT_COLUMNS}
        if not isinstance(row['Case_ID'], str) or not row['Case_ID'].startswith('CASE-'):
            raise ValueError('Case ID가 없거나 형식이 올바르지 않습니다.')
        if row['수혈 적정성 자동검토'] not in AUTO_RESULTS + ['분석대상 제외'] or row['체크리스트 일치성'] not in CHECK_RESULTS:
            raise ValueError('수정본의 자동검토 결과 값이 올바르지 않습니다.')
        rows.append(row)
    if not rows:
        raise ValueError('수정본에 사례가 없습니다.')
    frame = pd.DataFrame(rows, columns=RESULT_COLUMNS)
    if frame['Case_ID'].duplicated().any():
        raise ValueError('수정본에 중복된 Case ID가 있습니다.')
    # 기존 import 검증을 공유해 파일 내부 연결키, 판정값과 메모를 검증합니다.
    baseline = frame.copy()
    baseline['담당자 최종판정'] = '미검토'
    baseline['담당자 메모'] = ''
    changes = import_reviews(data, baseline)
    frame = baseline
    for _, change in changes.iterrows():
        frame.loc[frame['Case_ID'].eq(change['Case_ID']), EDIT_FIELDS] = [change[k] for k in EDIT_FIELDS]
    for field in RESULT_COLUMNS:
        if field not in ['Age', 'Hb']:
            frame[field] = frame[field].fillna('').astype(str)
    details = {case_id: [] for case_id in frame['Case_ID']}
    warnings = ['수정본에 저장된 자동검토 결과를 복원했습니다. 최신 Rule로 재평가한 결과가 아닙니다. 업로드 파일에 포함된 사례만 월간 집계에 반영됩니다.',
                '원본 없는 복원에서는 개별 Rule 상세표를 복원하지 않습니다. 저장된 개별 Rule 결과와 판단근거는 분석결과 표에서 확인할 수 있습니다.']
    return frame, details, warnings
