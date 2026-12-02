"""T-SAFE 촬영용 화면 (성과교류회 시연 동영상용).

실행: start_demo.bat 더블클릭 → 브라우저 http://127.0.0.1:8502
원래 화면: start.bat (app.py, 변경 없음)

- 이 파일은 자기 화면 설정(demo/.streamlit/config.toml)만 쓰도록 demo 폴더에 따로 둡니다.
- 자동 분류는 상위 폴더의 rule_engine.analyze_case를 그대로 호출합니다. 판정 기준과 결과는 원래 화면과 같습니다.
- 성명·등록번호 열은 excel_parser가 읽지 않으므로 화면과 결과 어디에도 나오지 않습니다.
- 외부 서버나 인터넷 연결을 사용하지 않습니다.
"""
import base64
import hashlib
import sys
import time
from functools import lru_cache, partial
from io import BytesIO
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]  # t-safe-lite 폴더 (판정·보고서 모듈 위치)
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

import altair as alt  # noqa: E402
import pandas as pd  # noqa: E402
import streamlit as st  # noqa: E402

from config import AUTO_RESULTS, CHECK_RESULTS
from excel_parser import read_excel
from export_utils import export_excel, import_reviews, restore_review_file
from report_stats import (change_text, indication_chart_data, month_options, monthly_frame,
                          previous_month_of, report_summary, summary_for_month)
from rule_engine import analyze_case, review_mask

TITLE = 'T-SAFE'
SUBTITLE = '수혈 적정성 검토 지원'
STEPS = ['① Excel 업로드', '② 자동 분류', '③ 최종판정 반영', '④ 월간 보고']
RESULT = '수혈 적정성 자동검토'
FINAL = '담당자 최종판정'
MEMO = '담당자 메모'
EXCLUDED = '분석대상 제외'
WAITING = ['미검토', '판단보류', '추가자료 확인']
XLSX = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'

# 강조색은 자동검토 결과 4분류에만 씁니다: (글자색, 옅은 바탕색, 한 줄 설명)
CLASSES = {
    '기준일치': ('#1E7A4F', '#E4F2EA', '기준 충족'),
    '추가확인': ('#9A5800', '#FBEFD9', '추가 정보 확인 필요'),
    '기준불일치 후보': ('#B3261E', '#FAE4E2', '기준과 맞지 않음 · 검토 필요'),
    '자료부족': ('#4C5A70', '#E8ECF1', '필수 입력값 누락'),
}
INK, MUTED, LINE, PANEL, NAVY = '#1F2A37', '#5F6B7A', '#D8DDE4', '#F5F7F9', '#2B4A72'
DONUT_COLORS = ['#2B4A72', '#7B8DA6', '#CBD3DE']  # 적정 / 부적정 / 최종판정 대기 (무채색 계열)

BASE_COLUMNS = ['Case_ID', '진료과', '진단코드', 'Hb', '선택 적응증', RESULT, '판단근거']
DISPLAY_NAMES = {'Case_ID': 'Case ID', RESULT: '자동검토 결과', FINAL: '최종판정', MEMO: '메모'}
FOOTER = ('자동검토는 1차 분류이며 최종판정은 담당자가 합니다 · 가상 데이터로 시연 · '
          '성명·등록번호는 읽지 않음 · 인터넷 연결 없이 이 PC 안에서만 처리')


# ───────────────────────── 공통 ─────────────────────────

def drop_zone_css(scope, first_line, height):
    """파일 올리기 칸: 빈 영역 전체를 누르거나 끌어다 놓는 자리로 보이게 하고 안내를 한글로 바꿉니다."""
    zone = f'{scope} [data-testid="stFileUploaderDropzone"]'
    button = f'{scope} [data-testid="stBaseButton-secondary"]'
    return f'''
    {zone} {{min-height: {height}; padding: 0; position: relative; border-radius: 12px;
        border: 2px dashed #9AA8BC; background: #F7F9FC;}}
    {zone}:hover {{border-color: {NAVY}; background: #EDF1F7;}}
    {zone} > span {{position: absolute; inset: 0; display: block;}}
    {button} {{width: 100%; height: 100%; background: transparent !important; border: none !important;
        box-shadow: none !important; display: flex; flex-direction: column;
        align-items: center; justify-content: center; gap: .6rem;}}
    {button} > div {{display: none;}}
    {button}::before {{content: '↑'; width: 2.8rem; height: 2.8rem; border-radius: 50%; background: {NAVY};
        color: #FFFFFF; font-size: 1.5rem; font-weight: 800;
        display: flex; align-items: center; justify-content: center;}}
    {button}::after {{content: '{first_line}\\A또는 파일을 끌어다 놓기'; white-space: pre; text-align: center;
        font-size: 1.05rem; font-weight: 700; line-height: 1.45; color: {INK};}}
    {scope} [data-testid="stFileUploaderDropzoneInstructions"] {{display: none;}}
    {zone}:has([data-testid="stFileChips"]) {{min-height: 0; padding: .5rem; border-style: solid;
        display: flex; align-items: center; justify-content: center;}}
    {scope} [data-testid="stBaseButton-borderlessIcon"] {{display: none;}}'''


def page_style():
    zones = (drop_zone_css('.st-key-main_upload', '여기를 눌러 수혈환자리스트 Excel 선택', '11rem')
             + drop_zone_css('[class*="st-key-final_upload_"]', '여기를 눌러 Excel 선택', '9.6rem'))
    st.markdown(f'''<style>
    .block-container {{max-width: 1600px; padding-top: 1.3rem; padding-bottom: 1rem;}}
    [data-testid="stHeader"] {{background: transparent;}}
    .ts-head {{display: flex; align-items: center; justify-content: space-between; gap: 2rem;
        border-bottom: 1px solid {LINE}; padding-bottom: .8rem; margin-bottom: 1rem;}}
    .ts-title {{font-size: 2.1rem; font-weight: 800; letter-spacing: -.02em; color: {INK};}}
    .ts-sub {{font-size: 1.2rem; color: {MUTED}; margin-left: .9rem; font-weight: 600;}}
    .ts-brand {{display: flex; align-items: center; gap: .9rem; color: {MUTED}; font-weight: 700;}}
    .ts-brand img {{height: 44px; width: auto; display: block;}}
    [class*="st-key-nav_"] button {{min-height: 3.3rem; border-radius: 12px;}}
    [class*="st-key-nav_"] button p {{font-size: 1.15rem; font-weight: 700;}}
    .ts-step-title {{font-size: 1.55rem; font-weight: 800; color: {INK}; margin: .4rem 0 .2rem;}}
    .ts-lead {{font-size: 1.05rem; color: {MUTED}; margin-bottom: .9rem;}}
    .ts-cards {{display: grid; grid-template-columns: repeat(4, minmax(0, 1fr)); gap: 1rem; margin: .2rem 0 .8rem;}}
    .ts-card {{border: 1px solid {LINE}; border-top: 7px solid; border-radius: 12px;
        padding: .6rem 1.1rem .7rem; background: #FFFFFF;}}
    .ts-card-label {{font-size: 1.2rem; font-weight: 800;}}
    .ts-card-value {{font-size: 2.5rem; font-weight: 800; line-height: 1.1;}}
    .ts-count {{text-align: right; font-weight: 700; color: {MUTED};}}
    [data-testid="stFileUploaderDropzone"] {{min-height: 9rem;}}
    [data-testid="stElementToolbar"] {{display: none;}}  /* 표·그래프 위 아이콘(눈·다운로드·돋보기) 숨김 */
    {zones}
    .st-key-apply_finals button {{min-height: 3.1rem; border-radius: 10px;}}
    .st-key-apply_finals button p {{font-size: 1.15rem; font-weight: 800;}}
    .ts-done {{min-height: 3.1rem; border: 2px solid {NAVY}; border-radius: 10px; color: {NAVY};
        display: flex; align-items: center; justify-content: center; font-size: 1.15rem; font-weight: 800;}}
    .ts-card-value span {{font-size: 1.1rem; font-weight: 700; margin-left: .25rem;}}
    .ts-card-note {{font-size: .95rem; color: {MUTED};}}
    .ts-box-title {{font-size: 1.2rem; font-weight: 800; color: {INK}; margin-bottom: .3rem;}}
    .ts-badge {{display: inline-block; border-radius: 8px; padding: .15rem .7rem; font-weight: 800;}}
    [data-testid="stMetric"] {{background: {PANEL}; border-radius: 12px; padding: .8rem 1.1rem;}}
    [data-testid="stMetricValue"] {{font-size: 2.3rem; font-weight: 800; color: {INK};}}
    [data-testid="stMetricLabel"] p {{font-size: 1.05rem; font-weight: 700; color: {MUTED};}}
    .ts-foot {{margin-top: 1.4rem; padding-top: .7rem; border-top: 1px solid {LINE};
        font-size: .9rem; color: {MUTED};}}
    @media (max-width: 900px) {{.ts-cards {{grid-template-columns: repeat(2, minmax(0, 1fr));}}}}
    </style>''', unsafe_allow_html=True)


@lru_cache(maxsize=1)
def logo_data():
    """병원 로고를 화면 크기에 맞게 줄여 한 번만 만들어 둡니다.

    원본(가로 8,825픽셀, 1MB)을 그대로 넣으면 단계를 바꿀 때마다 1.4MB씩 다시 보내 화면 전환이 느려집니다.
    """
    logo = ROOT / 'assets' / 'hospital-logo.jpg'
    if not logo.exists():
        return ''
    try:
        from PIL import Image
        with Image.open(logo) as image:
            image = image.convert('RGB')
            height = 132  # 화면 표시 높이 44px의 3배 (고해상도 화면에서도 선명하게)
            image = image.resize((round(image.width * height / image.height), height), Image.LANCZOS)
            buffer = BytesIO()
            image.save(buffer, 'JPEG', quality=92)
            return base64.b64encode(buffer.getvalue()).decode('ascii')
    except Exception:
        return base64.b64encode(logo.read_bytes()).decode('ascii')


def header():
    logo = logo_data()
    image = f'<img src="data:image/jpeg;base64,{logo}" alt="순천향대학교 천안병원">' if logo else ''
    st.markdown(f'''<div class="ts-head">
        <div><span class="ts-title">{TITLE}</span><span class="ts-sub">{SUBTITLE}</span></div>
        <div class="ts-brand">{image}<span>수혈관리실</span></div></div>''', unsafe_allow_html=True)


def go(step):
    st.session_state.step = step


def step_bar():
    has_results = 'results' in st.session_state
    reviewed = has_results and st.session_state.results[FINAL].ne('미검토').any()
    done = [has_results, has_results, reviewed, False]
    current = st.session_state.step
    for i, col in enumerate(st.columns(4, gap='small')):
        label = STEPS[i] + ('  ✓' if done[i] and i != current else '')
        col.button(label, key=f'nav_{i}', type='primary' if i == current else 'secondary',
                   width='stretch', on_click=go, args=(i,))


def step_title(title, lead=''):
    st.markdown(f'<div class="ts-step-title">{title}</div>' + (f'<div class="ts-lead">{lead}</div>' if lead else ''),
                unsafe_allow_html=True)


def badge(result):
    fg, bg, _ = CLASSES.get(result, (INK, PANEL, ''))
    return f'<span class="ts-badge" style="color:{fg};background:{bg}">{result}</span>'


def analysis_id():
    return hashlib.sha256(repr(st.session_state.upload_key).encode()).hexdigest()


def rbc_rows(frame):
    return frame[frame[RESULT].ne(EXCLUDED)]


# ───────────────────────── ① Excel 업로드 ─────────────────────────

def analyze(data, sheet=0, header_row=0):
    """원래 화면(app.analyze_upload)과 같은 순서로 같은 판정 함수를 호출합니다."""
    records, warnings, _ = read_excel(data, sheet, header_row)
    outputs, details = [], {}
    for record in records:
        output, evaluations = analyze_case(record)
        outputs.append(output)
        details[record['Case_ID']] = evaluations
    return pd.DataFrame(outputs), details, warnings


def step_upload():
    step_title('① Excel 업로드', '수혈환자리스트 Excel을 올리면 바로 자동 분류합니다.')
    uploaded = st.file_uploader('수혈환자리스트 Excel (.xlsx)', type=['xlsx'], key='main_upload')
    st.caption('병원 양식(2줄 머리글, 적응증 1/0 열)을 그대로 사용합니다 · 성명·등록번호 열은 읽지 않습니다')
    if uploaded is None:
        if 'results' in st.session_state:
            st.success(f"현재 파일: {st.session_state.source_filename} · {len(st.session_state.results):,}건 분류 완료")
        return
    data = uploaded.getvalue()
    try:
        with pd.ExcelFile(BytesIO(data), engine='openpyxl') as book:
            sheets = book.sheet_names
    except Exception:
        st.error('Excel 파일을 읽을 수 없습니다. 암호 없는 정상 .xlsx 파일인지 확인해 주세요.')
        return
    with st.expander('고급 설정 (시트 · 머리글 행)'):
        sheet = st.selectbox('분석할 시트', sheets, key='sheet')
        header_row = int(st.number_input('머리글 첫 줄 번호', min_value=1, max_value=100, value=1, key='header_row')) - 1
    key = (hashlib.sha256(data).hexdigest(), sheet, header_row)
    if st.session_state.get('upload_key') == key:
        st.success(f"현재 파일: {st.session_state.source_filename} · {len(st.session_state.results):,}건 분류 완료")
        return
    try:
        with st.spinner('자동 분류 중…'):
            started = time.perf_counter()
            frame, details, warnings = analyze(data, sheet, header_row)
            elapsed = time.perf_counter() - started
    except ValueError as error:
        st.error(str(error) if str(error).startswith('Excel 파일을 읽을 수 없습니다.')
                 else '데이터 형식을 확인해 주세요. 시트와 머리글 행을 확인하세요.')
        return
    except Exception:
        st.error('파일을 분석하지 못했습니다. 정상적인 .xlsx 파일인지, 시트와 머리글 행이 맞는지 확인해 주세요.')
        return
    if frame.empty:
        st.warning('분석할 데이터 행이 없습니다. 고급 설정에서 시트와 머리글 행을 확인해 주세요.')
        return
    for name in [k for k in st.session_state if k.startswith(('final_upload_', 'class_filter', 'case_pick'))]:
        st.session_state.pop(name, None)
    st.session_state.update(results=frame, details=details, warnings=warnings, upload_key=key,
                            elapsed=elapsed, source_filename=getattr(uploaded, 'name', '수혈환자리스트.xlsx'))
    st.session_state.pop('applied', None)
    st.session_state.step = 1
    st.rerun()


# ───────────────────────── ② 자동 분류 ─────────────────────────

def class_cards(frame):
    rbc = rbc_rows(frame)
    cells = []
    for name, (fg, _, note) in CLASSES.items():
        count = int(rbc[RESULT].eq(name).sum())
        share = f'{count / len(rbc):.1%}' if len(rbc) else '0.0%'
        cells.append(f'<div class="ts-card" style="border-top-color:{fg}">'
                     f'<div class="ts-card-label" style="color:{fg}">{name}</div>'
                     f'<div class="ts-card-value" style="color:{fg}">{count:,}<span>건</span></div>'
                     f'<div class="ts-card-note">{share} · {note}</div></div>')
    st.markdown('<div class="ts-cards">' + ''.join(cells) + '</div>', unsafe_allow_html=True)


def result_table(frame, show_all, height=None):
    base = [c for c in BASE_COLUMNS if c in frame.columns]
    columns = base + ([c for c in frame.columns if c not in base] if show_all else [])
    view = frame[columns].rename(columns=DISPLAY_NAMES)
    # 화면 표시만 바꿉니다: 빈 값이 영어 'None'으로 보이지 않게 글자로 바꿉니다.
    view['Hb'] = [('미입력' if pd.isna(v) else f'{float(v):.1f}') for v in pd.to_numeric(view['Hb'], errors='coerce')]
    if 'Age' in view:
        view['Age'] = [('' if pd.isna(v) else f'{float(v):.0f}') for v in pd.to_numeric(view['Age'], errors='coerce')]

    def paint(value):
        if value in CLASSES:
            fg, bg, _ = CLASSES[value]
            return f'color: {fg}; background-color: {bg}; font-weight: 700'
        return ''

    styler = view.style.map(paint, subset=['자동검토 결과'])
    st.dataframe(styler, hide_index=True, width='stretch', height=height or 'auto', row_height=40, column_config={
        'Case ID': st.column_config.TextColumn(width='small'),
        '진료과': st.column_config.TextColumn(width='small'),
        '진단코드': st.column_config.TextColumn(width='small'),
        '자동검토 결과': st.column_config.TextColumn(width='medium'),
        '판단근거': st.column_config.TextColumn(width='large'),
    })


def step_classify():
    frame = st.session_state.results
    rbc = rbc_rows(frame)
    excluded = len(frame) - len(rbc)
    elapsed = st.session_state.get('elapsed', 0)
    has_dx = any(c in frame and frame[c].fillna('').astype(str).str.strip().ne('').any() for c in ('진단코드', '진단명'))
    lead = (f'<b>{len(frame):,}건</b> 자동 분류 완료 · {max(elapsed, 0.1):.1f}초 · RBC {len(rbc):,}건'
            + (f' (RBC 외 {excluded:,}건은 분석대상 제외)' if excluded else '')
            + (' · 질환 적응증은 진단 기준으로 판정' if has_dx else ' · 진단 열 없음: 질환 적응증은 진료과 기준'))
    step_title('② 자동 분류', lead)
    for message in st.session_state.get('warnings', []):
        st.warning(message)
    class_cards(frame)
    left, middle, right = st.columns([3.2, 0.6, 0.9], vertical_alignment='center')
    with left:
        choice = st.segmented_control('표에 표시할 분류', ['전체', *AUTO_RESULTS], key='class_filter',
                                      default='전체', label_visibility='collapsed') or '전체'
    with right:
        show_all = st.toggle('모든 열 보기', key='show_all_columns')
    count_slot = middle.empty()
    table_area = st.container()  # 표를 검색칸보다 위에 보이게 자리를 먼저 잡습니다.
    shown = frame if choice == '전체' else frame[frame[RESULT].eq(choice)]
    with st.expander('진료과 · Case ID 검색'):
        a, b = st.columns(2)
        with a:
            departments = st.multiselect('진료과', sorted(frame['진료과'].unique()), key='dept_filter')
        with b:
            query = st.text_input('Case ID', key='case_search', placeholder='예: CASE-000012').strip()
        if departments:
            shown = shown[shown['진료과'].isin(departments)]
        if query:
            shown = shown[shown['Case_ID'].str.contains(query, case=False, regex=False)]
    count_slot.markdown(f'<div class="ts-count">{len(shown):,}건</div>', unsafe_allow_html=True)
    with table_area:
        result_table(shown, show_all, height=400)
    if not shown.empty:
        with st.expander('사례별 판단근거 자세히 보기'):
            case_id = st.selectbox('Case ID 선택', shown['Case_ID'].tolist(), key='case_pick')
            record = frame.loc[frame['Case_ID'].eq(case_id)].iloc[0]
            st.markdown(f"자동검토 결과 {badge(record[RESULT])}", unsafe_allow_html=True)
            st.text('판단근거: ' + record['판단근거'])
            st.text('추가확인사항: ' + (record['추가확인사항'] or '없음'))
            rules = pd.DataFrame(st.session_state.details.get(case_id, []))
            if not rules.empty:
                st.dataframe(rules[['Rule ID', '구분', '조건', '입력값', '평가결과', '판단근거', '추가확인사항']],
                             hide_index=True, width='stretch')


# ───────────────────────── ③ 최종판정 반영 ─────────────────────────

def download_name(review_only):
    stem = Path(st.session_state.get('source_filename', '수혈환자리스트.xlsx').replace('\\', '/')).stem
    return f"{stem}_{'검토필요사례' if review_only else '자동분류결과'}.xlsx"


def excel_maker(frame):
    """버튼을 누를 때만 Excel을 만듭니다(화면이 멈추지 않게). 내용은 원래 화면과 같은 export_excel입니다."""
    return partial(export_excel, frame.copy(), st.session_state.details, analysis_id())


def finals_hash(frame):
    return int(pd.util.hash_pandas_object(frame[['Case_ID', FINAL, MEMO]], index=False).sum())


def read_changes(uploaded, frame):
    """올린 Excel에서 바뀌는 최종판정을 읽습니다(원래 화면과 같은 import_reviews). 반환: (바뀌는 사례, 오류 문구)

    같은 파일·같은 최종판정 상태면 다시 읽지 않고 기억해 둔 결과를 씁니다(큰 파일도 화면이 빠르게 바뀌도록).
    """
    if uploaded is None:
        return None, None
    data = uploaded.getvalue()
    key = (hashlib.sha256(data).hexdigest(), analysis_id(), finals_hash(frame))
    cached = st.session_state.get('changes_cache')
    if cached and cached['key'] == key:
        return cached['value']
    try:
        value = import_reviews(data, frame, analysis_id()), None
    except ValueError as error:
        value = None, str(error)
    except Exception:
        value = None, '파일 형식을 확인해 주세요. 수정 내용은 반영하지 않았습니다.'
    st.session_state.changes_cache = {'key': key, 'value': value}
    return value


def apply_changes(changes):
    """반영 버튼 콜백: 누르는 즉시(화면을 다시 그리기 전에) 최종판정과 메모만 바꿉니다.

    자동검토 결과는 그대로입니다. 두 번 눌려도 같은 값을 다시 넣을 뿐이라 결과가 같습니다.
    """
    updated = st.session_state.results.copy()
    new = changes.set_index('Case_ID')
    mask = updated['Case_ID'].isin(new.index)
    for field in (FINAL, MEMO):
        updated.loc[mask, field] = updated.loc[mask, 'Case_ID'].map(new[field])
    st.session_state.results = updated
    st.session_state.applied = len(changes)
    # 같은 파일을 반영 후 상태와 다시 비교하면 바뀌는 사례가 없으므로, 파일을 다시 읽지 않도록 미리 기억해 둡니다.
    cached = st.session_state.get('changes_cache')
    if cached:
        file_key, batch_key, _ = cached['key']
        st.session_state.changes_cache = {'key': (file_key, batch_key, finals_hash(updated)),
                                          'value': (changes.iloc[0:0], None)}


def final_counts(frame):
    rbc = rbc_rows(frame)
    a, b, c = st.columns(3)
    a.metric('적정', f"{int(rbc[FINAL].eq('적정').sum()):,}건")
    b.metric('부적정', f"{int(rbc[FINAL].eq('부적정').sum()):,}건")
    c.metric('최종판정 대기', f"{int(rbc[FINAL].isin(WAITING).sum()):,}건")
    st.caption('RBC 기준 · 최종판정 대기 = 미검토 · 판단보류 · 추가자료 확인')


def step_finalize():
    frame = st.session_state.results
    step_title('③ 최종판정 반영', '담당자가 Excel에 입력한 최종판정을 다시 올려 한 번에 반영합니다.')
    review_rows = frame[review_mask(frame)]
    one, two, three = st.columns(3, gap='medium')
    with one:
        with st.container(border=True, height=260):
            st.markdown('<div class="ts-box-title">1 · 검토용 Excel 내려받기</div>', unsafe_allow_html=True)
            st.download_button(f'검토 필요 사례 Excel ({len(review_rows):,}건)', excel_maker(review_rows),
                               download_name(True), XLSX, key='download_review', type='primary', width='stretch',
                               on_click='ignore')
            st.download_button(f'전체 결과 Excel ({len(frame):,}건)', excel_maker(frame), download_name(False),
                               XLSX, key='download_all', width='stretch', on_click='ignore')
            st.caption('검토 필요 = 추가확인 · 기준불일치 후보 · 자료부족 · 체크리스트 불일치')
    with two:
        with st.container(border=True, height=260):
            st.markdown('<div class="ts-box-title">2 · Excel에서 최종판정 입력</div>', unsafe_allow_html=True)
            st.markdown("**‘담당자 최종판정’** 열에서 적정 · 부적정 · 판단보류 · 추가자료 확인 중 하나를 고르고 저장합니다.")
            st.caption('메모는 ‘담당자 메모’ 열에 적습니다. 다른 열은 수정하지 않습니다.')
    with three:
        with st.container(border=True, height=260):
            st.markdown('<div class="ts-box-title">3 · 입력한 Excel 다시 올리기</div>', unsafe_allow_html=True)
            uploaded = st.file_uploader('최종판정을 입력한 Excel', type=['xlsx'], key='final_upload_' + analysis_id(),
                                        label_visibility='collapsed')
            changes, problem = read_changes(uploaded, frame)
            # 반영 버튼은 올린 파일 바로 아래(3번 칸 안)에 둡니다.
            if changes is not None and not changes.empty:
                st.button(f'최종판정 반영 ({len(changes):,}건)', key='apply_finals', type='primary', width='stretch',
                          on_click=apply_changes, args=(changes,))
            elif changes is not None:
                st.markdown('<div class="ts-done">✓ 최종판정 반영 완료</div>', unsafe_allow_html=True)
    applied = st.session_state.pop('applied', None)
    if applied:
        st.success(f'최종판정 {applied:,}건을 반영했습니다. ④ 월간 보고에 바로 반영됩니다.')
    if problem:
        st.error(problem)
    elif changes is not None and changes.empty and not applied:
        st.info('올린 파일의 최종판정이 이미 모두 반영되어 있습니다.')
    elif changes is not None and not changes.empty:
        preview = changes.merge(frame[['Case_ID', RESULT]], on='Case_ID', how='left')
        st.markdown(f'<div class="ts-box-title">바뀌는 사례 {len(changes):,}건 미리 보기</div>', unsafe_allow_html=True)
        table = pd.DataFrame({
            'Case ID': preview['Case_ID'], '자동검토 결과': preview[RESULT],
            '이전 최종판정': preview['기존 최종판정'], '새 최종판정': preview[FINAL], '메모': preview[MEMO]})

        def paint(value):
            return f'color: {CLASSES[value][0]}; background-color: {CLASSES[value][1]}; font-weight: 700' if value in CLASSES else ''

        st.dataframe(table.style.map(paint, subset=['자동검토 결과']).map(lambda _: 'font-weight: 800', subset=['새 최종판정']),
                     hide_index=True, width='stretch', height=min(320, 44 + 40 * len(table)), row_height=40)
    if frame[FINAL].ne('미검토').any():
        final_counts(frame)


# ───────────────────────── ④ 월간 보고 ─────────────────────────

def load_comparison(data):
    """전월 비교 자료: 프로그램 결과 Excel이면 저장된 판정을, 원본이면 같은 판정 함수로 분석합니다."""
    try:
        frame, _, _ = restore_review_file(data)
        return frame, '결과 파일'
    except ValueError:
        pass
    with pd.ExcelFile(BytesIO(data), engine='openpyxl') as book:
        sheet = book.sheet_names[0]
    frame, _, _ = analyze(data, sheet, 0)
    return frame, '원본 파일'


def previous_input(month):
    previous_month = previous_month_of(month)
    with st.expander(f'전월({previous_month}) 비교 자료 올리기 · 선택'):
        uploaded = st.file_uploader('전월 Excel', type=['xlsx'], key='previous_upload', label_visibility='collapsed')
        if uploaded is not None:
            data = uploaded.getvalue()
            key = hashlib.sha256(data).hexdigest()
            if st.session_state.get('previous_file', {}).get('key') != key:
                try:
                    frame, kind = load_comparison(data)
                    st.session_state.previous_file = {'key': key, 'frame': frame, 'kind': kind}
                except Exception:
                    st.error('전월 비교 자료를 읽지 못했습니다. 프로그램 결과 Excel 또는 병원 양식 원본인지 확인하세요.')
        cached = st.session_state.get('previous_file')
        if not cached:
            st.caption('올리면 지표 아래에 전월 대비 증감이 표시됩니다.')
            return previous_month, None
        previous = summary_for_month(cached['frame'], previous_month)
        if previous is None:
            st.warning(f'비교 자료에 {previous_month} 처방 사례가 없습니다.')
        else:
            note = ' · 원본 파일이라 최종판정은 미검토로 집계' if cached['kind'] == '원본 파일' else ''
            st.caption(f"전월 비교 자료 {previous['total']:,}건 ({cached['kind']}){note}")
        if st.button('전월 비교 지우기', key='clear_previous'):
            st.session_state.pop('previous_file', None)
            st.rerun()
        return previous_month, previous


def donut(summary, rate, waiting):
    counts = [summary['final']['적정'], summary['final']['부적정'], waiting]
    names = [f'{name}  {count:,}건' for name, count in zip(['적정', '부적정', '최종판정 대기'], counts)]
    data = pd.DataFrame({'구분': names, '건수': counts, '순서': [0, 1, 2]})
    arc = alt.Chart(data).mark_arc(innerRadius=88, outerRadius=140, stroke='#FFFFFF', strokeWidth=2).encode(
        theta=alt.Theta('건수:Q', stack=True),
        color=alt.Color('구분:N', scale=alt.Scale(domain=names, range=DONUT_COLORS),
                        legend=alt.Legend(title=None, orient='right', labelFontSize=17, symbolSize=280,
                                          labelColor=INK, rowPadding=10)),
        order=alt.Order('순서:Q'), tooltip=[alt.Tooltip('구분:N'), alt.Tooltip('건수:Q', format=',')])
    center = alt.Chart(pd.DataFrame({'a': ['최종 적정률'], 'b': [rate]}))
    label = center.mark_text(dy=-16, fontSize=16, color=MUTED, fontWeight='bold').encode(text='a:N')
    value = center.mark_text(dy=14, fontSize=30, color=INK, fontWeight='bold').encode(text='b:N')
    st.altair_chart((arc + label + value).properties(height=330), width='stretch')


def indication_bars(summary):
    data = indication_chart_data(summary['code_frequency']).reset_index(names='적응증')
    # 적응증이 많아도 이름이 하나씩 빠지지 않게: 겹침 숨김을 끄고, 줄마다 높이를 충분히 줍니다.
    bars = alt.Chart(data).mark_bar(color='#6F86A6', cornerRadiusEnd=3, height=18).encode(
        y=alt.Y('적응증:N', sort=None, title=None,
                axis=alt.Axis(labelFontSize=16, labelLimit=260, labelColor=INK, labelOverlap=False)),
        x=alt.X('선택 건수:Q', title=None, axis=alt.Axis(labelFontSize=14, tickMinStep=1)),
        tooltip=[alt.Tooltip('적응증:N'), alt.Tooltip('선택 건수:Q', format=',')])
    text = bars.mark_text(align='left', dx=5, fontSize=15, color=INK).encode(text=alt.Text('선택 건수:Q', format=','))
    st.altair_chart((bars + text).properties(height=max(260, 27 * len(data))), width='stretch')


def step_report():
    frame = st.session_state.results
    months, missing = month_options(frame)
    if not months:
        step_title('④ 월간 보고')
        st.info('월간 보고를 만들려면 처방일자가 필요합니다.')
        return
    title_col, pick_col, pdf_col = st.columns([2.2, 1.6, 1.2], vertical_alignment='bottom')
    with pick_col:
        if len(months) > 1:
            month = st.segmented_control('보고 월', months, key='report_month', default=months[0],
                                         label_visibility='collapsed') or months[0]
        else:
            month = months[0]
    with title_col:
        step_title(f"④ 월간 보고 · {month.replace('-', '년 ')}월")
    pdf_slot = pdf_col.empty()
    report_frame = monthly_frame(frame, month)
    summary = report_summary(report_frame)
    _, previous = previous_input(month)
    final = summary['final']
    waiting = sum(final[v] for v in WAITING)
    rate = f"{final['적정'] / summary['final_completed']:.1%}" if summary['final_completed'] else '산출 불가'
    prev_final = previous['final'] if previous else {}
    cards = [('수혈 건수', summary['total'], previous['total'] if previous else None),
             ('최종 적정', final['적정'], prev_final.get('적정')),
             ('최종 부적정', final['부적정'], prev_final.get('부적정'))]
    columns = st.columns(5)
    for col, (name, count, before) in zip(columns, cards):
        col.metric(name, f'{count:,}건')
        if previous:
            col.caption(change_text(count, before))
    columns[3].metric('최종 적정률', rate)
    columns[3].caption('적정 ÷ (적정 + 부적정)')
    columns[4].metric('최종판정 대기', f'{waiting:,}건')
    columns[4].caption(f"미검토 {final['미검토']:,} · 판단보류 {final['판단보류']:,} · 추가자료 확인 {final['추가자료 확인']:,}")
    left, right = st.columns(2, gap='large')
    with left:
        st.markdown('<div class="ts-box-title">최종판정 결과 · RBC</div>', unsafe_allow_html=True)
        if summary['rbc']:
            donut(summary, rate, waiting)
        else:
            st.info('이 달에는 RBC 사례가 없습니다.')
    with right:
        st.markdown('<div class="ts-box-title">수혈 적응증별 선택 현황</div>', unsafe_allow_html=True)
        if summary['code_frequency']:
            indication_bars(summary)
        else:
            st.info('선택된 적응증이 없습니다.')
    with st.expander('추가 지표'):
        a, b, c = st.columns(3)
        a.metric('총 적응증 입력', f"{summary['selected_code_count']:,}건")
        b.metric('복수 적응증 사례', f"{summary['multiple_cases']:,}건")
        c.metric('체크리스트 불일치', f"{summary['check_mismatch']:,}건")
        checks = rbc_rows(report_frame)['체크리스트 일치성'].value_counts().reindex(CHECK_RESULTS, fill_value=0)
        st.bar_chart(checks.rename('건수'), color='#6F86A6', horizontal=True, sort=False, height=220)
        st.caption(f"RBC {summary['rbc']:,}건 · 분석대상 제외 {summary['excluded']:,}건"
                   + (f" · 처방일자 없음 {missing:,}건은 월간 집계에서 제외" if missing else ''))
    try:
        from report_utils import export_report  # 원래 화면과 같은 A4 1쪽 보고서
        pdf = partial(export_report, report_frame.copy(), {'month': month, 'missing_dates': missing, 'previous': previous})
        pdf_slot.download_button('월간보고서 PDF 내려받기', pdf, file_name=f'T-SAFE_월간보고서_{month}.pdf',
                                 mime='application/pdf', key='report_pdf', type='primary', width='stretch',
                                 on_click='ignore')
    except ImportError:
        pdf_slot.error('PDF 생성 패키지가 필요합니다.')


# ───────────────────────── 실행 ─────────────────────────

def main():
    st.set_page_config(page_title=TITLE, layout='wide', initial_sidebar_state='collapsed')
    st.session_state.setdefault('step', 0)
    page_style()
    header()
    step_bar()
    step = st.session_state.step
    try:
        if step == 0:
            step_upload()
        elif 'results' not in st.session_state:
            st.info('먼저 ① Excel 업로드에서 수혈환자리스트를 올려 주세요.')
        else:
            [step_classify, step_finalize, step_report][step - 1]()
    except Exception as error:
        # 예외 내용에는 원본 데이터가 포함될 수 있어 종류만 표시합니다.
        st.error(f'화면을 표시하는 중 문제가 발생했습니다 ({type(error).__name__}). 화면을 새로 고쳐 주세요.')
    st.markdown(f'<div class="ts-foot">{FOOTER}</div>', unsafe_allow_html=True)


if __name__ == '__main__':
    main()
