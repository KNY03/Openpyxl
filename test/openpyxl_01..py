# pip install openpyxl

from openpyxl import Workbook, load_workbook   # Workbook() = 새 엑셀 파일 생성, load_workbook() = 기존 엑셀 파일 불러오기

wb = Workbook()   # 새로운 엑셀 파일 생성
ws = wb.active   # 기본 시트를 가져와서 ws에 저장
ws.title='sample'   # 시트 이름을 'sample'로 변경
ws['B2'] = 42   # B2 셀에 42 입력
ws.append([1, 2, 3])
ws.append([1, 2, 3])
ws.append([1, 2, 3])
ws.append([4, 4, 4])   # append() = 한 줄(row)씩 추가
wb.save('openpyxll.xlsx')
wb.close()   # 파일 저장 후 닫기

wb = load_workbook(filename='openpyxll.xlsx')
ws = wb.active   # 방금 만든 엑셀 파일 다시 열기
ws['A1'] = 42
ws.cell(row=1, column=3).value = 333
ws.append(['aaa', 'bbb', 'ccc'])

print(ws['A1'].value)
print(ws['A2'].value)

ws2 = wb['sample']
print(ws2['A3'].value, ws2['B3'].value, ws2['C3'].value)
print(ws2['A4'].value, ws2['B4'].value, ws2['C4'].value)
print(ws2['A5'].value, ws2['B5'].value, ws2['C5'].value)

wb.save('openpyxll.xlsx')
wb.close()
