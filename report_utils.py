"""월간 대시보드를 A4 한 페이지 PDF로 생성합니다."""
from io import BytesIO
from pathlib import Path
import os
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import A4
from reportlab.lib.colors import HexColor
from reportlab.lib.utils import ImageReader
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from config import CHECK_RESULTS
from report_stats import report_summary, dashboard_values, change_text, indication_chart_data


def export_report(frame, metadata):
    if frame.empty:
        raise ValueError('보고할 사례가 없습니다.')
    fonts = Path(os.environ.get('WINDIR', 'C:/Windows')) / 'Fonts'
    for name, filename in [('ReportKR', 'malgun.ttf'), ('ReportBold', 'malgunbd.ttf')]:
        if name not in pdfmetrics.getRegisteredFontNames():
            pdfmetrics.registerFont(TTFont(name, str(fonts / filename)))
    buf = BytesIO()
    c = canvas.Canvas(buf, pagesize=A4)
    c.setTitle('월간 수혈관리 보고서')
    c.setAuthor('순천향 천안병원 수혈관리실')
    width, height = A4
    blue, ink = '#28569B', '#183658'
    s = report_summary(frame)
    previous = metadata.get('previous')
    month = metadata.get('month', '')

    def label(x, y, value, size=10, bold=False, color=ink):
        c.setFillColor(HexColor(color))
        c.setFont('ReportBold' if bold else 'ReportKR', size)
        c.drawString(x, height-y-size, str(value))

    def box(x,y,w,h,fill='#EEF4FB'):
        c.setFillColor(HexColor(fill)); c.setStrokeColor(HexColor('#D5E1EF'))
        c.roundRect(x,height-y-h,w,h,7,fill=1,stroke=1)

    label(30,27,'순천향 천안병원 수혈관리실',20,True)
    logo_path = Path(__file__).with_name('assets') / 'hospital-logo.jpg'
    if logo_path.exists():
        logo = ImageReader(str(logo_path))
        logo_width, logo_height = logo.getSize()
        display_width = 180
        display_height = display_width * logo_height / logo_width
        c.drawImage(logo, width-30-display_width, height-27-display_height,
                    width=display_width, height=display_height, mask='auto')
    label(30,60,month.replace('-', '년 ')+'월  |  월간 수혈관리 보고',13,True,blue)
    label(30,84,f"RBC {s['rbc']:,}건 · 분석대상 제외 {s['excluded']:,}건 · 업로드된 처방일자 기준",9)
    values = dashboard_values(s)
    prev_values = dict(dashboard_values(previous)) if previous else {}
    for i,(name,count) in enumerate(values):
        x,y=30+(i%3)*181,110+(i//3)*72
        box(x,y,172,64)
        label(x+12,y+8,name,10,True)
        label(x+12,y+24,f'{count:,}건',20,True,blue)
        label(x+12,y+50,change_text(count,prev_values.get(name)),7.5)
    rate = f"{s['final']['적정']/s['final_completed']:.1%}" if s['final_completed'] else '산출 불가'
    pending = sum(s['final'][v] for v in ['미검토','판단보류','추가자료 확인'])
    box(30,262,535,60,'#F5F8FC')
    label(42,270,'최종 적정률  '+rate,13,True,blue)
    label(300,270,f'판단보류·추가확인 대기  {pending:,}건',11,True,blue)
    label(42,295,'적정 ÷ (적정+부적정) · 최종판정 확정 RBC 기준',7.5)
    label(300,295,f"미검토 {s['final']['미검토']} / 보류 {s['final']['판단보류']} / 추가자료 {s['final']['추가자료 확인']}",7.5)

    def bars(x,y,w,title,items,label_width,pitch):
        label(x,y,title,10,True,blue)
        largest=max((v for _,v in items),default=0) or 1
        bar_width=w-label_width-32
        for i,(name,count) in enumerate(items):
            top=y+30+i*pitch
            label(x,top,name,8)
            c.setFillColor(HexColor('#E9EFF7'));c.rect(x+label_width,height-top-11,bar_width,8,fill=1,stroke=0)
            c.setFillColor(HexColor(blue));c.rect(x+label_width,height-top-11,bar_width*count/largest,8,fill=1,stroke=0)
            label(x+label_width+bar_width+5,top,str(count),8)
    rbc=frame[frame['수혈 적정성 자동검토'].ne('분석대상 제외')]
    checks=rbc['체크리스트 일치성'].value_counts().reindex(CHECK_RESULTS,fill_value=0)
    bars(30,340,190,'체크리스트 일치성 · RBC 사례',list(checks.items()),58,35)
    codes=indication_chart_data(s['code_frequency'])['선택 건수']
    items=list(codes.items())
    # 정의되지 않은 다수 코드도 A4 한 페이지를 유지합니다.
    if len(items)>19:
        items=items[:18]+[('기타 선택코드 합계',sum(v for _,v in items[18:]))]
    # 양쪽 그래프의 마지막 행 기준선을 맞춥니다.
    indication_pitch = min(32, 304 / max(1, len(items)-1))
    bars(245,340,320,'수혈 적응증별 선택 현황 · 전체 사례',items,142,indication_pitch)
    if not items: label(245,370,'선택된 적응증 없음',9)
    label(30,510,'최종판정 결과',10,True,blue)
    counts = [s['final']['적정'], s['final']['부적정'], pending]
    colors = ['#28569B', '#142F56', '#7CAAD4']
    cx, cy, radius = 125, height-583, 48
    angle = 90
    if s['rbc']:
        for count, color in zip(counts, colors):
            extent = -360 * count / s['rbc']
            if count:
                c.setFillColor(HexColor(color))
                c.wedge(cx-radius,cy-radius,cx+radius,cy+radius,angle,extent,fill=1,stroke=0)
            angle += extent
        c.setFillColor(HexColor('#FFFFFF'))
        c.circle(cx,cy,33,fill=1,stroke=0)
        c.setFillColor(HexColor(ink)); c.setFont('ReportKR',8)
        c.drawCentredString(cx,cy+6,'최종 적정률')
        c.setFont('ReportBold',14); c.drawCentredString(cx,cy-13,rate)
        for i,(name,count,color) in enumerate(zip(['적정','부적정','판단보류·추가확인'],counts,colors)):
            label(30,644+i*15,f'{name}  {count:,}건 ({count/s["rbc"]:.1%})',8,color=color)
    else:
        label(30,555,'집계할 RBC 사례 없음',9)
    for x,title in [(30,'작성자'),(305,'수혈관리실장')]:
        box(x,710,260,70,'#FFFFFF')
        label(x+14,725,title+' :',10)
        # 동일한 이름 기입란을 각 결재칸 중앙에 정렬합니다.
        c.setStrokeColor(HexColor(ink)); c.setLineWidth(0.6)
        c.line(x+114,height-740,x+217,height-740)
        label(x+226,725,'(인)',10)
        c.setFillColor(HexColor(ink)); c.setFont('ReportKR',9)
        c.drawRightString(x+246,height-763,'날짜: ______년 ____월 ____일')
    c.showPage(); c.save()
    return buf.getvalue()
