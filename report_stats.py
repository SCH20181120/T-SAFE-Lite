"""월간 통계 계산. Word 생성 패키지와 독립적입니다."""
import pandas as pd
from config import AUTO_RESULTS, FINAL_RESULTS, INDICATION_LABELS
from rule_engine import review_mask


def indication_chart_data(frequencies):
    return pd.DataFrame({'선택 건수': {
        INDICATION_LABELS.get(code, f'미정의 적응증 ({code})'): count
        for code, count in sorted(frequencies.items(), key=lambda item: tuple(int(part) for part in item[0].split('.')))
    }})


def indication_counts(frame):
    counts = []
    frequencies = {}
    raw_count = 0
    for value in frame['선택 적응증'].fillna(''):
        codes = set(c.strip() for c in str(value).split(',') if c.strip())
        raw_count += len(codes)
        # 2.2는 하위코드와 함께 선택됐으면 분류용 상위 체크로 보아 중복에서 제외.
        if any(c.startswith('2.2.') for c in codes):
            codes.discard('2.2')
        counts.append(len(codes))
        for code in codes:
            frequencies[code] = frequencies.get(code, 0) + 1
    return {'selected_code_count': raw_count, 'effective_code_count': sum(counts),
            'multiple_cases': sum(n > 1 for n in counts),
            'extra_selections': sum(max(n-1, 0) for n in counts),
            'single_cases': sum(n == 1 for n in counts),
            'code_frequency': dict(sorted(frequencies.items()))}


def report_summary(frame):
    total = len(frame)
    rbc_frame = frame[frame['수혈 적정성 자동검토'].ne('분석대상 제외')]
    rbc = len(rbc_frame)
    dates = pd.to_datetime(frame['처방일자'], errors='coerce', format='mixed')
    valid_dates = dates.dropna()
    period = '처방일자 확인 필요' if valid_dates.empty else f'{valid_dates.min():%Y-%m-%d} ~ {valid_dates.max():%Y-%m-%d}'
    return {
        **indication_counts(frame),
        'total': total, 'rbc': rbc, 'excluded': total-rbc,
        'period': period, 'missing_dates': int(dates.isna().sum()),
        'review': int(review_mask(frame).sum()),
        'check_mismatch': int(frame['체크리스트 일치성'].eq('불일치').sum()),
        'auto': {s: int(rbc_frame['수혈 적정성 자동검토'].eq(s).sum()) for s in AUTO_RESULTS},
        'final': {s: int(rbc_frame['담당자 최종판정'].eq(s).sum()) for s in FINAL_RESULTS},
        'indication_entered': int(frame['선택 적응증'].fillna('').str.strip().ne('').sum()),
        'rbc_indication_entered': int(rbc_frame['선택 적응증'].fillna('').str.strip().ne('').sum()),
        'final_completed': int(rbc_frame['담당자 최종판정'].isin(['적정', '부적정']).sum()),
        'memo_entered': int(frame.get('담당자 메모', pd.Series('', index=frame.index)).fillna('').astype(str).str.strip().ne('').sum()),
    }


def month_options(frame):
    dates = pd.to_datetime(frame['처방일자'], errors='coerce', format='mixed')
    return sorted(dates.dropna().dt.strftime('%Y-%m').unique(), reverse=True), int(dates.isna().sum())


def monthly_frame(frame, month):
    dates = pd.to_datetime(frame['처방일자'], errors='coerce', format='mixed')
    return frame.loc[dates.dt.strftime('%Y-%m').eq(month)].copy()


def dashboard_values(summary):
    return [('수혈 건수', summary['total']), ('총 적응증 입력', summary['selected_code_count']),
            ('복수 적응증 사례', summary['multiple_cases']), ('체크리스트 불일치', summary['check_mismatch']),
            ('최종 적정', summary['final']['적정']), ('최종 부적정', summary['final']['부적정'])]


def previous_summary(frame, month):
    previous = str(pd.Period(month, freq='M') - 1)
    rows = monthly_frame(frame, previous)
    return previous, report_summary(rows) if not rows.empty else None


def previous_month_of(month):
    return str(pd.Period(month, freq='M') - 1)


def summary_for_month(frame, month):
    """별도로 업로드한 전월 자료에서 해당 월 사례만 집계합니다. 사례가 없으면 None."""
    if frame is None or frame.empty:
        return None
    rows = monthly_frame(frame, month)
    return report_summary(rows) if not rows.empty else None


def change_text(value, previous):
    if previous is None:
        return '전월 비교자료 없음'
    delta = value - previous
    sign = '+' if delta > 0 else '-' if delta < 0 else '±'
    return f'전월 대비 {sign}{abs(delta):,}건 (전월 {previous:,}건)'


def monthly_conclusion(summary, month):
    return (f"{month} 전체 수혈 사례 {summary['total']}건 중 수혈 적응증 입력은 "
            f"{summary['indication_entered']}건, 미입력은 {summary['total']-summary['indication_entered']}건입니다. "
            f"선택코드 총 {summary['selected_code_count']}건 중 상위 분류 체크를 제외한 적응증은 {summary['effective_code_count']}건이며, 복수 적응증 사례는 {summary['multiple_cases']}건입니다. "
            f"RBC 분석 대상 {summary['rbc']}건의 담당자 최종판정은 적정 {summary['final']['적정']}건, "
            f"부적정 {summary['final']['부적정']}건, 미검토 {summary['final']['미검토']}건, "
            f"판단보류 {summary['final']['판단보류']}건, 추가자료 확인 {summary['final']['추가자료 확인']}건입니다. "
            f"체크리스트 불일치는 {summary['check_mismatch']}건입니다. "
            f"전체 사례 중 담당자 메모가 입력된 사례는 {summary['memo_entered']}건입니다.")


