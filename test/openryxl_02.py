from openpyxl import Workbook

wb = Workbook()   # 새로운 엑셀 파일 생성
# ws = wb.active
ws = wb.create_sheet('diary', 0)   # 'diary' 라는 이름의 시트를 0번째 위치(맨 앞)에 생성
                                              # 기존 기본 시트 대신 새 시트를 사용
data = [('홍길동', 80, 70, 90), ('이기자', 90, 60, 80), ('깅기자', 80, 80, 70)]   # 이름 국어 영어 수학 형태의 튜플 리스트
r = 1   # 행 번호 (1부터 시작)
c = 1   # 열 번호 (1 = A열)
for irum, kor, eng, math in data:
    ws.cell(row=r, column=c).value = irum   # 다음 행(A4)에 '합계' 입력
    ws.cell(row=r, column=c+1).value = kor
    ws.cell(row=r, column=c+2).value = eng
    ws.cell(row=r, column=c+3).value = math   # B열(국) C열(영) D열(수)의 합계를 계산하는 엑셀 수식
    r += 1

ws.cell(row=r, column=1).value = '합계'
ws.cell(row=r, column=2).value = '=sum(B1:B3)'
ws.cell(row=r, column=3).value = '=sum(C1:C3)'
ws.cell(row=r, column=4).value = '=sum(D1:D3)'

wb.save('openpyxl2.xlsx')
wb.close()