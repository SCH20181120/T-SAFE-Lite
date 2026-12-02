"""선택 Rule 평가 → 불일치 시 대체기준 검색 → 우선순위 집계.

2.2 하위 질환 적응증(2.2.1~2.2.4, 2.2.7)은 진단 정보가 있으면 질환(진단) 기준으로,
없으면 기존 진료과 기준으로 판정합니다. 기준값은 모두 config.py에 있습니다.
사용자 명세(config.py의 기준표) 이외의 의료 기준은 추정하지 않습니다.
"""
from config import *
import re
from excel_parser import number, clean, kcd_codes


def diagnosis(case):
    """사례의 진단 정보를 꺼냅니다. 반환: (정리된 진단코드 목록, 진단명 글자)

    진단코드 칸뿐 아니라 진단명 칸에 함께 적힌 코드(예: 'I21.9 급성 심근경색')도 찾습니다.
    """
    codes = list(dict.fromkeys(kcd_codes(case.get('진단코드')) + kcd_codes(case.get('진단명'))))
    return codes, clean(case.get('진단명'))


def kcd_in(code, spec):
    """진단코드가 기준 범위에 속하는지 확인합니다. spec 예: 'I20-I25', 'G45', 'Z51.1'"""
    def key(value):
        return value[0], int(value[1:3])
    spec = spec.strip().upper()
    if '-' in spec:
        start, end = (part.strip() for part in spec.split('-', 1))
        return key(start) <= key(code) <= key(end)
    return code == spec or code.startswith(spec + '.') or (len(spec) > 3 and code.startswith(spec))


def compact(text):
    """띄어쓰기·대소문자 차이를 없앤 비교용 글자."""
    return re.sub(r'\s+', '', str(text)).lower()


def diagnosis_rule(code, done, condition, dept, allowed, department_label, dx_codes, dx_name):
    """2.2 하위 질환 적응증을 진단 정보로 판정합니다(Hb 범위는 이미 확인된 상태).

    - 진단코드가 기준 범위에 있으면 기준일치(진료과와 무관)
    - 진단코드가 있는데 범위 밖이면: 진료과가 맞으면 추가확인, 아니면 불일치
    - 진단코드 없이 진단명만 있으면 보조 근거: 키워드+진료과 일치 → 기준일치, 키워드만 → 추가확인,
      키워드 없음 → 진료과가 맞으면 추가확인, 아니면 기존 진료과 판정과 같음
    """
    rule = DIAGNOSIS_RULES[code]
    group = f"{rule['name']}({', '.join(rule['codes'])})"
    dept_ok = dept in allowed
    if dx_codes:
        cond = f'{condition} AND 진단코드 ∈ {group}'
        hits = [c for c in dx_codes if any(kcd_in(c, spec) for spec in rule['codes'])]
        if hits:
            return done('기준일치', f"진단코드 {hits[0]} → {rule['name']}", condition=cond)
        shown = ', '.join(dx_codes[:3])
        if dept_ok:
            return done('추가확인', f"진료과 {dept}는 기준과 맞지만 진단코드 {shown}는 {rule['name']} 범위 밖",
                        '진단 확인 필요', cond)
        return done('불일치', f"진단코드 {shown}는 {rule['name']} 범위 밖", condition=cond)
    cond = f'{condition} AND 진료과={department_label} (진단명은 보조 근거)'
    keyword = next((k for k in rule['keywords'] if compact(k) in compact(dx_name)), None)
    if keyword and dept_ok:
        return done('기준일치', f"{department_label} · 진단명 '{keyword}' 일치", condition=cond)
    if keyword:
        return done('추가확인', f"진단명 '{keyword}' → {rule['name']} 후보", '진단코드 확인 필요', cond)
    if dept_ok:
        return done('추가확인', f"진료과 {dept}는 기준과 맞지만 진단명에서 {rule['name']} 관련 단어를 찾지 못함",
                    '진단 확인 필요', cond)
    if not dept:
        return done('자료부족', '진료과 미입력', '진료과 확인 필요', cond)
    return done('불일치', f'진료과={dept}로 {department_label}와 불일치 · 진단명도 해당 단어 없음', condition=cond)


def evaluate_rule(code, case, source='선택'):
    hb, age = number(case.get('Hb')), number(case.get('Age'))
    dept = clean(case.get('진료과')).upper().replace(' ', '')
    dx_codes, dx_name = diagnosis(case)
    inputs = f'Hb={hb}, Age={age}, 진료과={dept or "미입력"}'
    if dx_codes or dx_name:  # 진단 정보가 없으면 입력값 문구도 기존과 같게 둡니다.
        inputs += f', 진단코드={"/".join(dx_codes) or "없음"}' + (', 진단명=입력됨' if dx_name else '')
    result = {'Rule ID': code, '적응증 코드': code, '구분': source,
              '조건': '', '입력값': inputs,
              '평가결과': '불일치', '체크': '불일치', '판단근거': '', '추가확인사항': ''}

    def done(status, reason, note='', condition='', check=None):
        result.update({'평가결과': status, '판단근거': reason, '추가확인사항': note, '조건': condition,
                       '체크': check or {'기준일치': '일치', '추가확인': '확인필요', '자료부족': '확인필요', '불일치': '불일치'}[status]})
        return result

    if code in SELECTED_ONLY and code != '2.2.8':
        return done('기준일치', SELECTED_ONLY[code], condition='해당 체크리스트 선택', check='해당없음')
    if code == '5.1':
        reason = clean(case.get('기타사유'))
        normalized = re.sub(r'\s+', '', reason).lower()
        # 사용자 지정 업무 기준: 명시된 Hb 저하 사유와 실측 Hb <= 7을 함께 확인.
        hb_reason = normalized in {'hb저하', 'hb감소', 'hb8미만', 'hb<8', 'hb7이하', 'hb<=7', 'hb≤7', 'hb7미만', 'hb<7'}
        if hb_reason and hb is not None and 0 < hb <= 7:
            return done('기준일치', f'기타 사유: {reason}; 실측 Hb={hb}로 Hb 7 이하 충족',
                        condition='5.1 선택 AND 명시된 Hb 저하 사유 AND 0 < Hb <= 7')
        return done('추가확인', '기타 적응증', '기타항목 확인: ' + (clean(case.get('기타사유')) or '사유 미입력'), '5.1 선택')
    if code not in CODES:
        return done('추가확인', '미구현 적응증 코드', '적응증 코드 및 업무 Rule 확인 필요', '정의된 Rule 없음')
    if code == '2.2' and any(c.startswith('2.2.') and c in CODES for c in case.get('codes', [])):
        return done('상위항목', '선택된 2.2 하위 적응증에서 평가', condition='2.2 및 하위코드 함께 선택', check='해당없음')
    if hb is None:
        return done('자료부족', 'Hb 미입력', '수혈 전 Hb 결과 확인 필요', 'Hb 필수')
    if code == '2.1':
        return done('기준일치' if hb < HB_RULE_21 else '불일치', f'Hb < {HB_RULE_21}' if hb < HB_RULE_21 else f'Hb={hb}로 Hb < {HB_RULE_21}에 해당하지 않음', condition=f'Hb < {HB_RULE_21}')
    if code == '3.1':
        return done('추가확인' if hb < HB_RULE_31 else '불일치', f'Hb < {HB_RULE_31}' if hb < HB_RULE_31 else f'Hb={hb}로 3.1 기준 불일치', '수술 시행여부 확인' if hb < HB_RULE_31 else '', f'Hb < {HB_RULE_31}')
    if code == '3.2':
        condition = f'Hb >= {HB_RULE_31} AND 진료과 in MC, MP, NR, NS, CS'
        if hb >= HB_RULE_31 and not dept:
            return done('자료부족', '진료과 미입력', '진료과 확인 필요', condition)
        ok = hb >= HB_RULE_31 and dept in {'MC', 'MP', 'NR', 'NS', 'CS'}
        return done('기준일치' if ok else '불일치', '수술질환' if ok else '3.2의 Hb 및 진료과 조건 불일치', condition=condition)
    condition = f'{HB_RULE_22_MIN} <= Hb <= {HB_RULE_22_MAX}'
    if not HB_RULE_22_MIN <= hb <= HB_RULE_22_MAX:
        return done('불일치', f'Hb={hb}로 2.2 범위 불일치', condition=condition)
    if code == '2.2':
        return done('추가확인', '2.2 하위 적응증 미지정', '2.2.1~2.2.8 중 해당 하위 적응증 확인 필요', condition)
    if code == '2.2.8':
        return done('기준일치', '의사판단 선택 및 Hb 범위 충족', condition=condition + ' AND 2.2.8 선택')
    if code in DEPARTMENTS:
        allowed_list = [DEPARTMENTS[code], *DEPARTMENT_EXTRA.get(code, [])]
        allowed = set(allowed_list)
        department_label = '/'.join(allowed_list)
        if code in DIAGNOSIS_RULES and (dx_codes or dx_name):
            return diagnosis_rule(code, done, condition, dept, allowed, department_label, dx_codes, dx_name)
        # 진단 정보가 없으면 기존 진료과 기준 그대로 판정합니다.
        condition += f' AND 진료과={department_label}'
        if not dept:
            return done('자료부족', '진료과 미입력', '진료과 확인 필요', condition)
        ok = dept in allowed
        return done('기준일치' if ok else '불일치', department_label if ok else f'진료과={dept}로 {department_label}와 불일치', condition=condition)
    if age is None or age < 0 or not age.is_integer():
        return done('자료부족', '나이 미입력 또는 유효하지 않은 연 단위 나이', '연 단위 정수 나이 확인 필요', condition)
    if code == '2.2.5':
        return done('기준일치' if age >= ELDERLY_AGE else '불일치', '65세 이상 고령자' if age >= ELDERLY_AGE else '65세 미만', condition=condition + f' AND Age >= {ELDERLY_AGE}')
    return done('추가확인' if age == INFANT_AGE_PROXY else '불일치', '영유아 후보' if age == INFANT_AGE_PROXY else 'Age=0에 해당하지 않음', INFANT_NOTE if age == INFANT_AGE_PROXY else '', condition + ' AND Age=0')


def analyze_case(case):
    codes = list(dict.fromkeys(case.get('codes', [])))
    details = [evaluate_rule(code, case) for code in codes] if case.get('RBC', True) else []
    chosen = list(details)
    # 추가확인만인 선택은 그대로 유지(예: 3.1 Hb=7.9, 영유아 후보).
    # 명시적인 선택 불일치 또는 2.2 공통코드에서만 대체기준을 검색합니다.
    parent_only = '2.2' in codes and not any(c.startswith('2.2.') and c in CODES for c in codes)
    if details and (any(d['평가결과'] == '불일치' for d in chosen) or parent_only):
        details += [evaluate_rule(code, case, '대체검색') for code in SEARCHABLE if code not in codes]
    statuses = {d['평가결과'] for d in details}
    status = next((s for s in ['기준일치', '추가확인', '자료부족'] if s in statuses), '기준불일치 후보')
    checks = {d['체크'] for d in chosen}
    check = next((s for s in ['일치', '확인필요', '불일치', '해당없음'] if s in checks), '확인필요')
    if not codes:
        status = '자료부족'
    if not case.get('RBC', True):
        status, check = '분석대상 제외', '해당없음'
    matched = [d['Rule ID'] for d in details if d['평가결과'] == '기준일치']
    reasons = [f"{d['Rule ID']}: {d['판단근거']} [조건: {d['조건']}; 입력: {d['입력값']}]" for d in details if d['평가결과'] != '불일치']
    if not reasons:
        reasons = [f"{d['Rule ID']}: {d['판단근거']}" for d in details]
    notes = list(dict.fromkeys(d['추가확인사항'] for d in details if d['추가확인사항']))
    if not codes and case.get('RBC', True):
        reasons, notes = ['선택 적응증 미입력'], ['선택 적응증 확인 필요']
    if not case.get('RBC', True):
        reasons, notes = ['RBC 이외 제제 또는 항목명 미확인'], ['항목명 확인 필요'] if not case.get('혈액제제') else []
    output = {k: case.get(k, '') for k in ['Case_ID', '처방일자', '처방일시', '진료과', 'Age', '항목코드', '혈액제제', '처방수량', '실시수량', 'Hb 검사일자', 'Hb']}
    dx_codes, dx_name = diagnosis(case)
    output.update({'진단코드': ', '.join(dx_codes), '진단명': dx_name})
    output.update({'선택 적응증': ', '.join(codes), '개별 Rule 결과': ' / '.join(f"{d['Rule ID']}({d['구분']})={d['평가결과']}" for d in details),
                   '실제 일치 기준': ', '.join(matched), '수혈 적정성 자동검토': status, '체크리스트 일치성': check,
                   '판단근거': ' / '.join(reasons), '체크리스트 검토': ' / '.join(f"{d['Rule ID']}: {d['평가결과']} ({d['판단근거']})" for d in chosen),
                   '추가확인사항': ' / '.join(notes), '담당자 최종판정': '미검토', '담당자 메모': ''})
    return output, details


def review_mask(frame):
    return frame['수혈 적정성 자동검토'].isin(['추가확인', '기준불일치 후보', '자료부족']) | frame['체크리스트 일치성'].eq('불일치')
