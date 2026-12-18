from openpyxl import Workbook

wb = Workbook()
ws = wb.active
ws.title = "Instrument List"

ws.append(["Tag No.", "서비스", "형식"])
ws.append(["TT-101", "반응기 출구 온도", "열전대"])
ws.append(["PT-101", "공급 압력", "압력 전송기"])

wb.save("instrument_list.xlsx")
print("엑셀 파일 생성 완료")