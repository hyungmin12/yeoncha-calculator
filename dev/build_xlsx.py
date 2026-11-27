import sys, openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.comments import Comment
import datetime as dt

def build(path, people, ref=None, nrows=300):
    wb=openpyxl.Workbook(); ws=wb.active; ws.title='연차'
    F='맑은 고딕'; base=Font(name=F,size=11); bold=Font(name=F,size=11,bold=True)
    inp=PatternFill('solid',start_color='FFF2CC'); head=PatternFill('solid',start_color='00463C')
    thin=Side(style='thin',color='D9E1DD')
    ws['A1']='기준일'; ws['A1'].font=bold
    ws['B1']= ref if ref else '=TODAY()'; ws['B1'].number_format='yyyy-mm-dd'; ws['B1'].fill=inp; ws['B1'].font=bold
    ws['B1'].comment=Comment('기본값은 =TODAY() 라서 파일을 열 때마다 오늘 기준으로 다시 계산됩니다. 미래/과거 날짜를 직접 넣으면 그 날 기준으로 미리 볼 수 있어요.','연차 계산기')
    ws['C1']='← 기본은 오늘(=TODAY()). 날짜를 직접 넣으면 그 날 기준으로 계산됩니다'
    ws['C1'].font=Font(name=F,size=10,color='5A6B65')
    ws['A2']='노란 칸(이름·입사일·사용 연차)만 입력하세요. 사용 연차는 현재 연차 기간에 쓴 일수이며, 새 기간이 시작되면 0으로 바꿔 주세요. 4행은 예시입니다.'
    ws['A2'].font=Font(name=F,size=10,color='5A6B65')
    hdr=['이름','입사일','근속 년','근속 개월','연차 개수','사용 연차','남은 연차','근속 표시','다음 발생일','발생 후 연차','(계산용)']
    for i,h in enumerate(hdr,1):
        c=ws.cell(3,i,h); c.font=Font(name=F,size=11,bold=True,color='FFFFFF'); c.fill=head; c.alignment=Alignment(horizontal='center')
    for i in range(nrows):
        r=i+4; B=f'B{r}'
        if i < len(people):
            ws[f'A{r}']=people[i][0]; ws[B]=people[i][1]
            if len(people[i])>2: ws[f'F{r}']=people[i][2]
        ws[f'C{r}']=f'=IF({B}="","",IF({B}>$B$1,0,DATEDIF({B},$B$1,"y")))'
        ws[f'D{r}']=f'=IF({B}="","",IF({B}>$B$1,0,DATEDIF({B},$B$1,"ym")))'
        ws[f'E{r}']=f'=IF({B}="","",IF({B}>$B$1,0,IF(C{r}<1,MIN(DATEDIF({B},$B$1,"m"),11),MIN(25,15+INT((C{r}-1)/2)))))'
        ws[f'G{r}']=f'=IF({B}="","",E{r}-N(F{r}))'
        ws[f'H{r}']=f'=IF({B}="","",IF({B}>$B$1,"입사 예정",IF(C{r}=0,D{r}&"개월",C{r}&"년 "&D{r}&"개월")))'
        ws[f'K{r}']=f'=IF({B}="","",IF({B}>$B$1,1,IF(C{r}<1,DATEDIF({B},$B$1,"m")+1,(C{r}+1)*12)))'
        ws[f'I{r}']=f'=IF({B}="","",IF(DAY(EDATE({B},K{r}))<DAY({B}),EDATE({B},K{r})+1,EDATE({B},K{r})))'
        ws[f'J{r}']=f'=IF({B}="","",IF({B}>$B$1,1,IF(C{r}<1,IF(K{r}>=12,15,K{r}),MIN(25,15+INT(C{r}/2)))))'
        for col in 'ABCDEFGHIJK':
            c=ws[f'{col}{r}']; c.font=base; c.border=Border(bottom=thin)
        ws[f'A{r}'].fill=inp; ws[B].fill=inp; ws[f'F{r}'].fill=inp
        ws[B].number_format='yyyy-mm-dd'; ws[f'I{r}'].number_format='yyyy-mm-dd'
        ws[f'E{r}'].font=Font(name=F,size=11,color='00463C')
        ws[f'G{r}'].font=Font(name=F,size=11,bold=True,color='00463C')
        for col in 'CDEJ': ws[f'{col}{r}'].number_format='0'
        ws[f'F{r}'].number_format='0.0;-0.0;0'; ws[f'G{r}'].number_format='0.0;[Red]-0.0;0'
    dv=DataValidation(type='date',operator='greaterThan',formula1='DATE(1950,1,1)',showErrorMessage=True,errorTitle='날짜 형식',error='입사일은 2024-03-02 같은 날짜로 입력해 주세요.')
    ws.add_data_validation(dv); dv.add(f'B4:B{nrows+3}')
    for col,w in zip('ABCDEFGHIJK',[14,13,9,10,10,10,10,14,13,12,10]): ws.column_dimensions[col].width=w
    ws.column_dimensions['K'].hidden=True
    ws.freeze_panes='A4'
    # 기준표
    g=wb.create_sheet('계산 기준')
    g['A1']='근로기준법 제60조 · 입사일 기준'; g['A1'].font=Font(name=F,size=13,bold=True)
    rows=[('근속 기간','연차 일수','비고'),('1년 미만','월 1일 (최대 11일)','매월 개근 시 발생, 입사 1년이 되는 날까지 사용'),]
    for y in range(1,22):
        rows.append((f'{y}년'+(' 이상' if y==21 else ''), f'=MIN(25,15+INT(({y}-1)/2))', '출근율 80% 이상' if y==1 else ('2년마다 1일 가산' if y==3 else ('최대 25일' if y==21 else ''))))
    for i,row in enumerate(rows):
        for j,v in enumerate(row):
            c=g.cell(i+3,j+1,v); c.font=bold if i==0 else base
            if i>1 and j==1: c.number_format='0"일"'
    g['A27']='※ 상시 5인 이상 사업장 기준입니다. 회사가 회계연도 기준으로 연차를 운영하면 실제 일수가 다를 수 있습니다.'
    g['A28']='※ 1년 미만 기간의 "연차 개수"는 매월 개근했다고 가정한 누적 월차 일수입니다.'
    g['A27'].font=g['A28'].font=Font(name=F,size=10,color='5A6B65')
    for col,w in zip('ABC',[14,20,44]): g.column_dimensions[col].width=w
    wb.save(path)

if __name__=='__main__':
    build(sys.argv[1], [('홍길동 (예시)', dt.datetime(2024,3,2), 3)])
