"""가상 EMR 처방 화면. 업무 데이터에 접근하지 않고 기존 판정 엔진만 호출."""
from copy import deepcopy
from html import escape
import streamlit as st
from rule_engine import analyze_case, evaluate_rule

mock_patient_data = dict(name='샘플환자 A', registration='DEMO-0001', sex='여성', blood_type='A+', weight_kg=60, display_date='2026-10-28', Hb=6.8, Age=70, dept='MH', diagnosis='Z51.1 : 신생물에 대한 화학요법기간을 위하여 보건서비스와 접하고 있는 사람')


def mock_fetch_from_emr(patient_id='DEMO-0001'):
    return deepcopy(mock_patient_data)


def preview_evaluation(patient, component):
    case={'Hb':patient['Hb'],'Age':patient['Age'],'진료과':patient['dept'], 'RBC':component in ('P-RBC','F-RBC'),'혈액제제':component,'codes':['2.1','2.2.7','2.2.5']}
    result,details=analyze_case(case)
    return result, {code:evaluate_rule(code,case) for code in case['codes']}


def render_preview():
    st.info('이 화면은 예시(Preview)입니다. 실제 병원 EMR 시스템과 연동되어 있지 않으며, 화면의 환자 정보와 검사 수치는 모두 가상의 샘플입니다.')
    st.markdown('''<style>
    .block-container{max-width:1800px;padding-top:1rem}
    .st-key-preview_name input:disabled,.st-key-preview_registration input:disabled{color:#102f49!important;-webkit-text-fill-color:#102f49!important;background:#e4edf5!important;opacity:1!important;font-weight:700}
    .st-key-preview_request button{background:#003e59!important;color:#fff!important;border-color:#003e59!important}
    .st-key-preview_request button p{color:#fff!important;font-weight:700}

    .emr-title{background:#002c3b;color:white;padding:9px 14px;font-size:13px}
    .emr-badge{background:#ffda48;color:#123342;border-radius:3px;padding:3px 10px;margin-right:12px;font-weight:bold}
    .emr-menu{display:flex;flex-wrap:wrap;gap:4px;background:#3b7200;color:white;padding:8px 12px;font-size:14px}
    .emr-menu-item{background:#2d5c00;border:1px solid #81a95b;padding:8px 12px;white-space:nowrap;border-radius:2px}
    .emr-menu-item.active{background:#002c3b;border-color:#246174;font-weight:bold}
    .emr-action{display:inline-block;background:#003c56;border:1px solid #68a0b8;padding:3px 10px;margin:3px 2px;border-radius:2px;line-height:1.6;white-space:nowrap}
    .emr-banner{background:#005d79;color:white;padding:12px 16px;line-height:2.25;font-size:13px;margin-bottom:26px}
    .emr-field{display:inline-block;vertical-align:middle;background:#e6f3f8;color:#082c43;border:1px solid #6197ad;font-weight:700;padding:3px 16px;margin:4px;border-radius:3px;font-size:15px;line-height:1.8}
    .emr-flag{display:inline-block;background:#003c56;color:white;border:1px solid #68a0b8;border-radius:2px;margin:3px 2px;padding:3px 10px;font-size:12px;line-height:1.6;white-space:nowrap}
    .emr-heading{font-size:21px;font-weight:bold;color:#043d4d;background:#f3f7fa;border-bottom:3px solid #0087ac;padding:14px;margin-bottom:18px}
    .emr-card{background:#f3faee;border:1px solid #cfe4c2;border-radius:5px;padding:15px;margin:12px 0;color:#193b5d;min-height:76px}
    .emr-card small{display:block;color:#566f82;margin-bottom:4px}.emr-card b{font-size:15px}
    .emr-summary{background:#002c3b;color:#ffda48;text-align:center;padding:14px;font-weight:bold;border-radius:4px;margin-top:14px}
    .emr-foot{background:#002c3b;color:#cde5ee;padding:8px 14px;font-size:12px;margin-top:28px}
    </style>
    <div class="emr-title"><span class="emr-badge">예시 화면</span>[예시용 EMR 템플릿] 2026년 10월 28일 13시 00분 | 진료부서 (예시)</div>
    <div class="emr-menu"><span class="emr-menu-item">기초정보관리</span><span class="emr-menu-item">채혈</span><span class="emr-menu-item">접수관리</span><span class="emr-menu-item">결과입력</span><span class="emr-menu-item">조회출력</span><span class="emr-menu-item">외부검사</span><span class="emr-menu-item">미생물관리</span><span class="emr-menu-item active">혈액은행관리</span><span class="emr-menu-item">정도관리</span><span class="emr-menu-item">종합검증</span><span class="emr-menu-item">물품관리</span><span class="emr-menu-item">청구/재고관리</span></div>
    <div class="emr-banner">◀ <span class="emr-field">2026-10-28 (수)</span> ▶ <span class="emr-field">DEMO-0001</span><span class="emr-field">샘플환자 A</span>　☆　<span class="emr-action">병원행선</span><span class="emr-action">환자접수</span><span class="emr-action">인계접수</span><span class="emr-action">담당자</span><span class="emr-action">통합결과</span><br>
    성별 여성　 혈액형 A+　 몸무게 60 kg　 <span class="emr-field">000000-0000000</span><br>
    <span class="emr-action">진료과 / 담당의</span><span class="emr-action">입원일 : --------</span><span class="emr-flag">낙상</span><span class="emr-flag">연명</span><span class="emr-flag">사생활</span><span class="emr-flag">욕창</span><span class="emr-flag">VVIP</span><span class="emr-flag">IC</span><span class="emr-flag">협력</span><span class="emr-flag">적정성</span><span class="emr-flag">DNR</span><span class="emr-flag">HPC</span><span class="emr-flag">Device</span><span class="emr-flag">ADR</span><br>
    <span class="emr-action">응급실/EM호</span><span class="emr-action">HAD: --</span><span class="emr-action">POD: --</span><span class="emr-action">ICUD: --</span><span class="emr-action">본인</span><span class="emr-action">의뢰</span><span class="emr-action">회신</span><span class="emr-action">보험: --</span><span class="emr-action">BSA: --</span><span class="emr-action">BMI: --</span><span class="emr-action">Cr: --</span><span class="emr-action">P/T: --</span></div>
    '''.replace('\n    ', '\n'), unsafe_allow_html=True)
    p=mock_fetch_from_emr()
    left,right=st.columns(2,gap='large')
    with left:
        with st.container(border=True,height='content'):
            st.markdown('<div class="emr-heading">🩸 수혈처방</div>',unsafe_allow_html=True)
            st.text_input('환자 이름',p['name'],disabled=True,key='preview_name')
            st.text_input('등록번호',p['registration'],disabled=True,key='preview_registration')
            component=st.radio('혈액성분',['P-RBC','F-RBC','PC','FFP'],horizontal=True,key='preview_component')
            units=st.number_input('혈액 수량 (Unit)', min_value=1, value=1, step=1,
                                  key='preview_units', help='예시 처방 수량입니다. 숫자를 입력하거나 + / − 버튼으로 변경하세요.')
            st.markdown('<p style="margin:0 0 4px">선택사항</p>',unsafe_allow_html=True)
            opt1,opt2=st.columns(2)
            with opt1:
                use_filter=st.checkbox('Filter 사용',key='preview_filter',help='백혈구제거 필터 사용 여부 (예시 처방 옵션)')
            with opt2:
                irradiated=st.checkbox('방사선조사',key='preview_irradiation',help='방사선조사 혈액 요청 여부 (예시 처방 옵션)')
            requested=st.button('▶ 적정성 검토 요청',type='primary',width='stretch',key='preview_request')
    with right:
        with st.container(border=True,height='content'):
            st.markdown('<div class="emr-heading">🎯 환자 맞춤형 적정성 추천</div>',unsafe_allow_html=True)
            if requested:
                options=[name for name,on in (('Filter 사용',use_filter),('방사선조사',irradiated)) if on]
                st.caption(f'요청 혈액성분: {component} · 수량: {units} Unit · 선택사항: {", ".join(options) or "없음"} (예시)')
                result,rules=preview_evaluation(p,component)
                rbc=component in ('P-RBC','F-RBC')
                def card(title,value):
                    st.markdown(f'<div class="emr-card"><small>{escape(title)}</small><b>{escape(value)}</b></div>',unsafe_allow_html=True)
                card(('✓ 기준 · '+rules['2.1']['조건']) if rbc else '환자 검사 정보 · RBC 기준 적용 제외',f'환자의 Hb 결과 : {p["Hb"]} g/dL')
                card('환자의 진단명 · EMR 수집 정보 (이 예시 화면에서는 판정에 쓰지 않음)',p['diagnosis'])
                card('고령자 기준 · 65세 이상 / 연령 정보',f'환자 나이 : {p["Age"]}세')
                text='기준일치 · 수혈 적정성 인정 (예시 결과)' if result['수혈 적정성 자동검토']=='기준일치' else result['수혈 적정성 자동검토']+' · RBC 전용 엔진 (예시 결과)'
                st.markdown(f'<div class="emr-summary">{escape(text)}</div>',unsafe_allow_html=True)
                st.caption('예시 요약이며 최종판정은 미검토입니다. Hb 기준으로 일치하며, 진단명·나이 카드가 각각 적응증 일치를 뜻하지는 않습니다.' if rbc else 'PC·FFP는 현재 RBC 판정 엔진의 분석대상이 아닙니다.')
            else:
                st.info('왼쪽에서 혈액성분을 선택하고 적정성 검토 요청을 누르세요.')
    if requested and component in ('P-RBC','F-RBC'):
        with st.expander('기존 Rule 엔진 판정 근거'):
            st.dataframe([{k:r[k] for k in ['Rule ID','조건','평가결과','판단근거']} for r in rules.values()],hide_index=True,width='stretch')
            st.caption('고령자·암 관련 적응증은 기존 엔진에서 Hb 7~10 범위를 함께 요구합니다. 진단코드 기준 판정은 업로드한 Excel에 진단코드 열이 있을 때 적용되며, 이 예시 화면은 진료과 기준으로 판정합니다.')
    st.markdown('<div class="emr-foot">독립 예시 화면 · 실제 처방 / DB 저장 / API 전송 없음　 |　 접속 정보 비공개 · 예시 템플릿</div>',unsafe_allow_html=True)
