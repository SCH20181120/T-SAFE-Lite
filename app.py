"""실행: python -m streamlit run app.py"""
import hashlib
import base64
import importlib
from pathlib import Path
from io import BytesIO
from datetime import date
import pandas as pd
import streamlit as st
from config import AUTO_RESULTS, CHECK_RESULTS, FINAL_RESULTS, DIAGNOSIS_RULE_VERSION
from excel_parser import read_excel
from rule_engine import analyze_case, review_mask
from export_utils import export_excel, import_reviews, restore_review_file


def hospital_header():
    """네이티브 테마 색을 사용하므로 표와 입력창도 밝은/어두운 모드에 대응합니다."""
    st.markdown('''<style>
    .block-container {max-width: 1440px; padding-top: 2rem; padding-bottom: 3rem;}
    .hospital-brand {width: min(100%, 430px); justify-self: end;}
    .hospital-logo {background: #FFFFFF; border-radius: 10px;
        padding: 12px 16px; width: 100%; box-sizing: border-box;}
    .hospital-logo img {display: block; width: 100%; height: auto;}
    .hospital-label {text-align: right; margin-top: .6rem;
        font-size: 1rem; font-weight: 600; letter-spacing: .06em;
        color: #FFFFFF;}
    .hospital-hero {background: linear-gradient(115deg, #204784, #2867AA);
        display: grid; grid-template-columns: minmax(0, 1.2fr) minmax(0, 1fr);
        align-items: center; gap: 2rem;
        color: #FFFFFF; border-radius: 14px; padding: 1.8rem 2rem;
        margin-bottom: 1rem; border-left: 6px solid #8FD0FF;}
    @media (max-width: 700px) {
        .hospital-hero {grid-template-columns: minmax(0, 1fr); padding: 1.5rem; gap: 1.5rem;}
        .hospital-brand {justify-self: start;}
    }
    .hospital-hero h1 {color: #FFFFFF; margin: 0; padding: 0 0 .4rem;
        font-size: clamp(2rem, 4vw, 3rem);}
    .hospital-hero p {color: #FFFFFF; margin: 0; font-size: 1.15rem;}
    h1 {letter-spacing: -.04em;}
    h2, h3 {letter-spacing: -.02em;}
    [data-testid="stMetric"] {background: #244F88;
        border-radius: 12px; padding: 1rem 1.2rem; border-top: 4px solid #78BCEB;}
    [data-testid="stMetricValue"], [data-testid="stMetricLabel"],
    [data-testid="stMetricLabel"] p {color: #FFFFFF;}
    [data-testid="stFileUploader"] {border: 1px solid #4B98CE;
        border-radius: 12px; padding: 1rem;}
    [data-testid="stForm"] {border: 1px solid #4B98CE; border-radius: 12px;}
    [data-testid="stDownloadButton"] button,
    [data-testid="stFormSubmitButton"] button {
        background: #28569B; color: #FFFFFF; border: 1px solid #73B9EF;}
    [data-testid="stDownloadButton"] button:hover,
    [data-testid="stFormSubmitButton"] button:hover {
        background: #1D447F; color: #FFFFFF; border-color: #A6DAFF;}
    [data-testid="stDownloadButton"] button:focus-visible,
    [data-testid="stFormSubmitButton"] button:focus-visible {
        outline: 3px solid #73B9EF; outline-offset: 3px;}
    </style>''', unsafe_allow_html=True)
    logo = Path(__file__).with_name('assets') / 'hospital-logo.jpg'
    brand = ''
    if logo.exists():
        encoded = base64.b64encode(logo.read_bytes()).decode('ascii')
        brand = f'''<div class="hospital-brand">
        <div class="hospital-logo"><img src="data:image/jpeg;base64,{encoded}"
        alt="순천향대학교 천안병원 · Soon Chun Hyang University Hospital Cheonan"></div>
        <div class="hospital-label">수혈관리실</div></div>'''
    st.markdown(f'''<section class="hospital-hero">
    <div><h1>T-SAFE Lite</h1><p>수혈 적정성 1차 자동검토 지원 시스템</p></div>
    {brand}</section>''', unsafe_allow_html=True)


def analyze_upload(data, sheet, header):
    import rule_engine
    importlib.reload(rule_engine)
    records, warnings, mapping = read_excel(data, sheet, header)
    outputs, details = [], {}
    for record in records:
        output, evaluations = rule_engine.analyze_case(record)
        outputs.append(output)
        details[record['Case_ID']] = evaluations
    return pd.DataFrame(outputs), details, warnings, mapping


def load_comparison_file(data):
    """전월 비교용 Excel을 읽습니다. 프로그램 결과 파일이면 저장된 판정을, 원본 수혈환자리스트면 현재 Rule로 분석합니다."""
    try:
        frame, _, _ = restore_review_file(data)
        return frame, '결과 파일'
    except ValueError:
        pass
    with pd.ExcelFile(BytesIO(data), engine='openpyxl') as book:
        sheet = book.sheet_names[0]
    frame, _, _, _ = analyze_upload(data, sheet, 0)
    return frame, '원본 파일'


def previous_report_input(month):
    from report_stats import previous_month_of, summary_for_month
    previous_month = previous_month_of(month)
    uploaded = st.file_uploader(f'전월({previous_month}) 비교 자료 Excel', type=['xlsx'], key='previous_upload',
                                help='전월에 분석했던 자료를 올리세요. 프로그램에서 다운로드한 결과 Excel(최종판정 포함) 또는 원본 수혈환자리스트를 사용할 수 있습니다.')
    if uploaded is None:
        st.session_state.pop('previous_file', None)
        st.caption(f'전월({previous_month}) 자료를 올리면 전월 대비 증감이 표시됩니다. 현재 파일의 다른 월 사례는 전월 비교에 사용하지 않습니다.')
        return previous_month, None
    data = uploaded.getvalue()
    key = hashlib.sha256(data).hexdigest()
    cached = st.session_state.get('previous_file')
    if not cached or cached['key'] != key:
        try:
            frame, kind = load_comparison_file(data)
        except Exception:
            st.error('전월 비교 자료를 읽지 못했습니다. 프로그램 결과 Excel 또는 병원 양식 원본인지 확인하세요.')
            return previous_month, None
        cached = {'key': key, 'frame': frame, 'kind': kind, 'name': getattr(uploaded, 'name', '')}
        st.session_state.previous_file = cached
    previous = summary_for_month(cached['frame'], previous_month)
    if previous is None:
        st.warning(f'업로드한 비교 자료에 {previous_month} 처방 사례가 없습니다. 전월 자료가 맞는지 확인하세요.')
    else:
        note = ' · 원본 파일이라 최종 적정/부적정은 0건(미검토)으로 집계됩니다' if cached['kind'] == '원본 파일' else ''
        st.caption(f"전월 비교 자료: {cached['name']} ({cached['kind']}) · {previous_month} 사례 {previous['total']:,}건{note}")
    return previous_month, previous


def dashboard(frame):
    total = len(frame)
    rbc = int(frame['수혈 적정성 자동검토'].ne('분석대상 제외').sum())
    counts = [('전체 수혈 건수', total, total), ('RBC 분석 건수', rbc, total), ('기타 제제·항목 미확인', total-rbc, total)]
    counts += [(name, int(frame['수혈 적정성 자동검토'].eq(name).sum()), rbc) for name in AUTO_RESULTS]
    counts += [('체크리스트 불일치', int(frame['체크리스트 일치성'].eq('불일치').sum()), rbc)]
    for start in (0, 4):
        for col, (label, count, denominator) in zip(st.columns(4), counts[start:start+4]):
            col.metric(label, f'{count:,}건')
            col.caption(f'{count/denominator:.1%}' if denominator else '0.0%')
    st.caption('전체·RBC·기타 비율의 분모: 전체 건수 / 자동결과·체크리스트 불일치 비율의 분모: RBC 분석 건수. 건수는 환자 수가 아닌 Excel 행 수입니다.')


def result_view():
    case_tab, review_tab, monthly_tab = st.tabs(['AI활용 1차 검토', '수혈관리실 검토', '월간보고'])
    with case_tab:
        st.caption('AI 활용 교육 프로젝트의 1차 검토 화면입니다. 현재 자동판정은 사전에 정의한 Rule로 수행하며, 외부 AI 모델을 호출하지 않습니다.')
        case_review()
    with review_tab:
        review_upload()
        human_review()
    with monthly_tab:
        hospital_report(st.session_state.results)


def human_review():
    frame = st.session_state.results
    st.subheader('수혈관리실 최종판정')
    st.caption('Excel 일괄 반영 또는 아래 사례별 입력으로 검토할 수 있습니다. 저장하면 월간보고에도 반영됩니다.')
    case_id = st.selectbox('검토할 Case ID', frame['Case_ID'].tolist(), key='human_case')
    record = frame.loc[frame['Case_ID'].eq(case_id)].iloc[0]
    st.write(f"자동검토: {record['수혈 적정성 자동검토']} / 체크리스트: {record['체크리스트 일치성']}")
    st.text('판단근거: ' + record['판단근거'])
    st.text('추가확인사항: ' + (record['추가확인사항'] or '없음'))
    with st.form('review_' + case_id):
        final = st.selectbox('담당자 최종판정', FINAL_RESULTS, index=FINAL_RESULTS.index(record['담당자 최종판정']))
        memo = st.text_area('담당자 메모', value=record['담당자 메모'], key='case_memo_' + case_id)
        if st.form_submit_button('담당자 검토 저장'):
            index = frame.index[frame['Case_ID'].eq(case_id)][0]
            st.session_state.results.loc[index, ['담당자 최종판정', '담당자 메모']] = [final, memo]
            st.rerun()


def excel_download_name(review_only=False):
    name = st.session_state.get('source_filename', '수혈환자리스트.xlsx')
    stem = Path(name.replace('\\', '/')).stem
    for suffix in ('_AI검토_검토대상', '_AI검토'):
        if stem.endswith(suffix):
            stem = stem[:-len(suffix)]
            break
    return f"{stem}_AI검토{'_검토대상' if review_only else ''}.xlsx"


def analysis_id():
    return hashlib.sha256(repr(st.session_state.upload_key).encode()).hexdigest()


def review_upload():
    with st.expander('수혈관리실 검토 Excel 재업로드', expanded=True):
        st.write('① AI활용 1차 검토 탭에서 결과 다운로드 → ② Excel의 담당자 최종판정·담당자 메모 수정 → ③ 아래에 업로드하고 변경내용 반영')
        st.caption('행 정렬 및 일부 사례만 업로드할 수 있습니다. 자동검토 열·Case ID·숨김 연결정보는 유지하세요. 빈 메모는 기존 메모를 지웁니다. 앱을 다시 시작했다면 같은 원본 파일·시트·머리글로 먼저 분석하세요.')
        uploaded = st.file_uploader('수혈관리실에서 수정한 결과 Excel', type=['xlsx'], key='review_upload_' + analysis_id())
        if uploaded is None:
            return
        try:
            changes = import_reviews(uploaded.getvalue(), st.session_state.results, analysis_id())
        except ValueError as error:
            st.error(str(error))
            return
        except Exception:
            st.error('검토 파일 형식을 확인해 주세요. 수정 내용은 반영하지 않았습니다.')
            return
        if changes.empty:
            st.success('현재 결과와 동일합니다. 추가로 반영할 변경이 없습니다.')
            return
        st.write(f'변경 예정: {len(changes)}건')
        st.dataframe(changes, hide_index=True, width='stretch')
        if st.button('검토 변경내용 반영', key='apply_reviews'):
            updated = st.session_state.results.copy()
            for _, row in changes.iterrows():
                mask = updated['Case_ID'].eq(row['Case_ID'])
                updated.loc[mask, ['담당자 최종판정', '담당자 메모']] = [row['담당자 최종판정'], row['담당자 메모']]
                st.session_state.pop('case_memo_' + row['Case_ID'], None)
            st.session_state.results = updated
            st.rerun()


def case_review():
    frame = st.session_state.results
    dashboard(frame)
    st.subheader('검토 대상')
    only_review = st.checkbox('검토가 필요한 사례만 표시', value=True)
    filtered = frame[review_mask(frame)] if only_review else frame.copy()
    with st.expander('필터 및 Case ID 검색', expanded=True):
        left, right = st.columns(2)
        filters = [
            ('수혈 적정성 자동검토', AUTO_RESULTS + ['분석대상 제외'], left),
            ('체크리스트 일치성', CHECK_RESULTS, right),
            ('진료과', sorted(frame['진료과'].unique()), left),
            ('선택 적응증', sorted({v for s in frame['선택 적응증'] for v in s.split(', ') if v}), right),
            ('실제 일치 기준', sorted({v for s in frame['실제 일치 기준'] for v in s.split(', ') if v}), left),
        ]
        for field, options, col in filters:
            values = col.multiselect(field, options)
            if values:
                if field in ['선택 적응증', '실제 일치 기준']:
                    filtered = filtered[filtered[field].apply(lambda value: bool(set(value.split(', ')) & set(values)))]
                else:
                    filtered = filtered[filtered[field].isin(values)]
        query = right.text_input('Case ID 검색', key='case_search').strip()
        if query:
            filtered = filtered[filtered['Case_ID'].str.contains(query, case=False, regex=False)]
    st.caption(f'표시 사례: {len(filtered)}건. 담당자 판정은 아래 상세 화면에서 저장합니다.')
    st.dataframe(filtered, hide_index=True, width='stretch')
    if not filtered.empty:
        st.subheader('사례 상세 — 자동검토')
        case_id = st.selectbox('Case ID 선택', filtered['Case_ID'].tolist())
        record = frame.loc[frame['Case_ID'].eq(case_id)].iloc[0]
        for title, fields in [
            ('기본정보', ['Case_ID', '처방일자', '처방일시', '진료과', '진단코드', '진단명', 'Age']),
            ('수혈정보', ['항목코드', '혈액제제', '처방수량', '실시수량']),
            ('검사정보', ['Hb', 'Hb 검사일자']),
            ('체크리스트', ['선택 적응증', '체크리스트 일치성', '체크리스트 검토']),
        ]:
            with st.expander(title, expanded=True):
                # 수정본 복원 자료처럼 일부 열(예: 진단코드)이 없을 수 있어 get으로 읽습니다.
                values = [record.get(f) for f in fields]
                st.dataframe(pd.DataFrame({'항목': fields, '값': [str(v) if pd.notna(v) and str(v) != '' else '미입력' for v in values]}), hide_index=True, width='stretch')
        st.write('Rule 평가 상세')
        st.dataframe(pd.DataFrame(st.session_state.details[case_id]), hide_index=True, width='stretch')
        st.info('수혈 적정성 자동검토: ' + record['수혈 적정성 자동검토'])
        st.text('실제 일치 기준: ' + (record['실제 일치 기준'] or '없음'))
        st.text('판단근거: ' + record['판단근거'])
        st.text('추가확인사항: ' + (record['추가확인사항'] or '없음'))
        st.caption('최종판정 입력은 수혈관리실 검토 탭에서 진행하세요.')
    st.subheader('Excel 결과 다운로드')
    st.caption('저장된 담당자 판정·메모를 포함합니다. 검토대상 다운로드는 화면 필터와 무관하게 모든 검토대상을 포함합니다.')
    download_cols = st.columns(2)
    for col, label, selected_frame, filename in [
        (download_cols[0], '전체 분석결과 다운로드', frame, excel_download_name()),
        (download_cols[1], '검토대상만 다운로드', frame[review_mask(frame)], excel_download_name(True)),
    ]:
        col.download_button(label, export_excel(selected_frame, st.session_state.details, analysis_id()), filename, 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')


def refresh_report_modules(names=('report_stats',)):
    """Streamlit 재실행 시 이전 버전의 보고서 모듈이 남지 않게 갱신합니다."""
    version = hashlib.sha256(b''.join(
        Path(__file__).with_name(name + '.py').read_bytes() for name in ('report_stats', 'report_utils')
    )).hexdigest()
    for name in names:
        module = importlib.import_module(name)
        if getattr(module, '_report_source_version', None) != version:
            importlib.invalidate_caches()
            importlib.reload(module)
            module._report_source_version = version


def hospital_report(frame):
    refresh_report_modules()
    from report_stats import month_options, monthly_frame, report_summary, indication_chart_data, dashboard_values, change_text
    st.subheader('순천향 천안병원 수혈관리실')
    months, missing_dates = month_options(frame)
    if missing_dates:
        st.warning(f'처방일자 누락 또는 해석 불가 {missing_dates}건은 월간 집계에서 제외됩니다.')
    if not months:
        st.info('월간 보고서를 만들려면 처방일자 입력이 필요합니다.')
        return
    month = st.radio('보고 대상 월', months, horizontal=True, key='report_month')
    st.write(month.replace('-', '년 ') + '월')
    report_frame = monthly_frame(frame, month)
    summary = report_summary(report_frame)
    previous_month, previous = previous_report_input(month)
    values = dashboard_values(summary)
    previous_values = dict(dashboard_values(previous)) if previous else {}
    for start in (0, 3):
        for col, (name, count) in zip(st.columns(3), values[start:start+3]):
            col.metric(name, f'{count:,}건')
            col.caption(change_text(count, previous_values.get(name)))
    st.caption('총 적응증 입력: 선택코드 합계(상위 2.2 포함). 복수 적응증 사례: 서로 다른 적응증 2개 이상 선택한 사례이며 하위코드와 함께 선택한 2.2는 제외합니다.')
    st.caption('체크리스트 불일치: 선택 체크리스트가 환자 데이터와 맞지 않는 RBC 사례 수입니다. 최종 부적정과는 별개입니다.')
    a, b = st.columns(2)
    rate = f"{summary['final']['적정']/summary['final_completed']:.1%}" if summary['final_completed'] else '산출 불가'
    a.metric('최종 적정률', rate)
    a.caption('최종 적정 ÷ (최종 적정+최종 부적정) · RBC 확정판정 기준')
    pending = sum(summary['final'][v] for v in ['미검토', '판단보류', '추가자료 확인'])
    b.metric('판단보류·추가확인 대기', f'{pending:,}건')
    b.caption(f"미검토 {summary['final']['미검토']} · 판단보류 {summary['final']['판단보류']} · 추가자료 확인 상태 {summary['final']['추가자료 확인']} (메모 입력 건수와 별개)")
    st.caption(f"RBC {summary['rbc']}건 · 분석대상 제외 {summary['excluded']}건 · " + (f"전월({previous_month})은 별도로 업로드한 비교 자료 기준입니다." if previous else f"전월({previous_month}) 비교 자료 없음"))
    left, right = st.columns(2)
    with left:
        st.write('체크리스트 일치성 · RBC 사례')
        rbc = report_frame[report_frame['수혈 적정성 자동검토'].ne('분석대상 제외')]
        checks = rbc['체크리스트 일치성'].value_counts().reindex(CHECK_RESULTS, fill_value=0)
        st.bar_chart(checks.rename('건수'), color='#4B98CE', horizontal=True, sort=False)
        st.subheader('최종판정 결과')
        if summary['rbc']:
            import altair as alt
            categories = ['적정', '부적정', '판단보류·추가확인']
            final_data = pd.DataFrame({
                '최종판정': categories,
                '건수': [summary['final']['적정'], summary['final']['부적정'], pending],
                '순서': [0, 1, 2],
            })
            final_data['비율'] = final_data['건수'] / summary['rbc']
            chart = alt.Chart(final_data).mark_arc(innerRadius=75, outerRadius=120).encode(
                theta=alt.Theta('건수:Q', stack=True),
                color=alt.Color('최종판정:N', scale=alt.Scale(
                    domain=categories, range=['#28569B', '#142F56', '#7CAAD4']),
                    legend=alt.Legend(title=None, orient='bottom')),
                order=alt.Order('순서:Q'),
                tooltip=[alt.Tooltip('최종판정:N'), alt.Tooltip('건수:Q', format=',.0f'),
                         alt.Tooltip('비율:Q', format='.1%')],
            ).properties(height=290)
            center = alt.Chart(pd.DataFrame({'label': ['최종 적정률'], 'value': [rate]}))
            title = center.mark_text(dy=-12, fontSize=13, color='#7CAAD4').encode(text='label:N')
            value = center.mark_text(dy=14, fontSize=26, fontWeight='bold', color='#4B98CE').encode(text='value:N')
            st.altair_chart(chart + title + value, width='stretch')
            with st.container():
                st.write(f"**RBC 전체 {summary['rbc']:,}건**")
                for row in final_data.to_dict('records'):
                    st.write(f"**{row['최종판정']}** · {row['건수']:,}건 ({row['비율']:.1%})")
                st.caption('판단보류·추가확인에는 미검토 사례가 포함됩니다. 비율은 해당 월 RBC 전체 사례 기준입니다.')
        else:
            st.info('해당 월에 최종판정 비율을 표시할 RBC 사례가 없습니다.')
    with right:
        st.write('수혈 적응증별 선택 현황 · 전체 사례')
        if summary['code_frequency']:
            st.bar_chart(indication_chart_data(summary['code_frequency']), color='#28569B', horizontal=True, sort=False,
                         height=max(320, len(summary['code_frequency']) * 32))
        else:
            st.info('선택된 적응증이 없습니다.')
        st.caption('복수 선택 가능 · 하위코드와 함께 선택한 2.2는 제외합니다.')
    st.subheader('결재')
    a, b = st.columns(2)
    for col, title in [(a, '작성자'), (b, '수혈관리실장')]:
        with col:
            st.html(f'''<div translate="no" class="notranslate" style="border:1px solid #7CAAD4;border-radius:10px;padding:18px;">
                <div style="display:flex;align-items:center;gap:12px;">
                    <span>{title} :</span><span style="margin-left:auto;width:40%;border-bottom:1px solid currentColor;height:1.4em;"></span><span>(인)</span>
                </div>
                <div style="text-align:right;margin-top:18px;">날짜: ______년 ____월 ____일</div>
            </div>''')
    try:
        refresh_report_modules(('report_utils',))
        from report_utils import export_report
        data = export_report(report_frame, {'month': month, 'missing_dates': missing_dates, 'previous': previous})
        st.download_button('A4 한 페이지 월간보고서 PDF 다운로드', data,
            file_name=f'T-SAFE_월간보고서_{month}.pdf', mime='application/pdf',
            key='monthly_report_pdf', on_click='ignore')
    except ImportError:
        st.error('PDF 생성 패키지가 필요합니다. requirements.txt의 패키지를 설치해 주세요.')
    except Exception:
        st.error('PDF를 만들지 못했습니다. 한글 글꼴과 보고 대상 데이터를 확인해 주세요.')


def main():
    st.set_page_config(page_title='T-SAFE Lite', layout='wide')
    if st.query_params.get('preview') == 'emr':
        import emr_preview
        preview_version = hashlib.sha256(Path(emr_preview.__file__).read_bytes()).hexdigest()
        if getattr(emr_preview, '_loaded_version', None) != preview_version:
            importlib.invalidate_caches()
            importlib.reload(emr_preview)
            emr_preview._loaded_version = preview_version
        emr_preview.render_preview()
        return
    st.sidebar.link_button('🔮 완성형 미리보기 (EMR 연동 시)', '?preview=emr')
    st.sidebar.caption('별도 탭에서 가상 데이터로 열립니다.')
    hospital_header()
    st.caption('화면 테마는 오른쪽 위 ⋮ → Settings → Theme에서 Light / Dark로 변경할 수 있습니다.')
    st.write('수혈환자리스트를 기반으로 RBC 수혈 사례의 Hb, 연령, 진료과 및 수혈 적응증 정보를 분석하여 1차 검토를 지원합니다.')
    st.warning('본 시스템의 자동검토 결과는 수혈 적정성에 대한 최종 의학적 판단을 의미하지 않습니다. 최종 판단은 수혈관리 담당자가 환자의 임상정보를 종합하여 수행해야 합니다.')
    st.caption('로컬 PoC · 원본 파일 수정 없음 · 성명/환자명/등록번호/환자번호 결과 제외 · 비식별 또는 가상 데이터 사용')
    st.info('검토 내용은 현재 브라우저 세션 메모리에만 보관됩니다. 파일·시트·머리글 변경 또는 종료 전에 결과를 다운로드하세요. 기타사유와 메모 등 자유입력에는 개인정보를 넣지 마세요.')
    mode = st.radio('시작 방법', ['원본 Excel 분석', '수정본만 불러오기'], horizontal=True, key='input_mode')
    uploaded = st.file_uploader('수혈환자리스트 Excel 업로드' if mode == '원본 Excel 분석' else '검토 결과 수정본 Excel 업로드', type=['xlsx'], key='main_upload_' + mode)
    if uploaded is None:
        for key in ['results', 'details', 'upload_key', 'source_filename']:
            st.session_state.pop(key, None)
        st.write('병원 양식처럼 2줄 병합 머리글과 적응증별 1/0 열이 있는 파일도 자동 인식합니다. 적응증 열에 1은 선택, 0은 미선택으로 입력하세요.')
        return
    st.session_state.source_filename = getattr(uploaded, 'name', '수혈환자리스트.xlsx')
    data = uploaded.getvalue()
    if mode == '수정본만 불러오기':
        key = ('restored-review', hashlib.sha256(data).hexdigest())
        if st.session_state.get('upload_key') != key:
            try:
                frame, details, warnings = restore_review_file(data)
            except ValueError as error:
                st.error(str(error))
                return
            except Exception:
                st.error('수정본을 복원하지 못했습니다. 프로그램에서 다운로드한 결과 파일인지 확인하세요.')
                return
            for widget in list(st.session_state):
                if widget.startswith('case_memo_') or widget in ['human_case', 'report_month']:
                    st.session_state.pop(widget, None)
            st.session_state.update(results=frame, details=details, warnings=warnings, mapping={}, upload_key=key)
        for message in st.session_state.warnings:
            st.warning(message)
        show_results()
        return
    try:
        with pd.ExcelFile(BytesIO(data), engine='openpyxl') as book:
            sheets = book.sheet_names
        sheet = st.selectbox('분석할 시트', sheets)
        header = int(st.number_input('컬럼명이 있는 행 번호', min_value=1, max_value=100, value=1)) - 1
        st.caption('2줄 병합 머리글은 첫 번째 줄의 행 번호를 지정하세요. Hb 검사일자/결과와 각 적응증 코드 열을 자동으로 구분합니다.')
        # 분석 코드 변경 후에는 동일 파일도 다시 분석해 이전 세션 결과를 버립니다.
        code_version = hashlib.sha256(b''.join(
            Path(__file__).with_name(name).read_bytes()
            for name in ('excel_parser.py', 'rule_engine.py', 'config.py')
        )).hexdigest()
        key = (code_version, hashlib.sha256(data).hexdigest(), sheet, header)
        if st.session_state.get('upload_key') != key:
            for old in ['results', 'details', 'upload_key']:
                st.session_state.pop(old, None)
            frame, details, warnings, mapping = analyze_upload(data, sheet, header)
            st.session_state.update(results=frame, details=details, warnings=warnings, mapping=mapping, upload_key=key)
        for message in st.session_state.warnings:
            st.warning(message)
        if {'진단코드', '진단명'} & set(st.session_state.mapping):
            st.caption(f'진단 열을 찾았습니다 · 2.2 하위 질환 적응증은 질환(진단) 기준으로 판정합니다 (기준표 {DIAGNOSIS_RULE_VERSION})')
        else:
            st.caption('진단 열이 없어 2.2 하위 질환 적응증은 진료과 기준으로 판정합니다')
        with st.expander('Excel 구조 분석: 인식된 분석 항목'):
            # 원본 컬럼명/원본 행은 표시하지 않습니다.
            st.write(', '.join(st.session_state.mapping.keys()))
        if st.session_state.results.empty:
            st.warning('분석할 데이터 행이 없습니다. 시트와 머리글 행 번호를 확인해 주세요.')
            return
    except ValueError as error:
        st.error(str(error) if str(error).startswith('Excel 파일을 읽을 수 없습니다.') else '데이터 형식을 확인해 주세요. 선택한 시트의 컬럼명과 입력값을 확인하세요.')
        return
    except Exception:
        st.error('파일 분석 또는 결과 생성 중 문제가 발생했습니다. 정상적인 .xlsx 파일인지, 선택한 시트와 머리글 행이 맞는지 확인해 주세요.')
        return
    show_results()


def show_results():
    try:
        result_view()
    except Exception as error:
        # 예외 내용에는 원본 데이터가 포함될 수 있어 종류만 표시합니다.
        st.error(f'결과 화면을 표시하는 중 문제가 발생했습니다 ({type(error).__name__}). '
                 '분석 결과는 현재 세션에 유지되어 있습니다. 화면을 다시 실행해 주세요. '
                 '계속되면 오류 종류와 발생한 탭을 알려주세요.')
        st.download_button('현재 검토 결과 Excel 보관',
            export_excel(st.session_state.results, st.session_state.details, analysis_id()),
            't-safe-lite-recovery.xlsx',
            'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')


if __name__ == '__main__':
    main()
