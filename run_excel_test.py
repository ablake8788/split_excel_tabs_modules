import openpyxl

wb = openpyxl.Workbook()

ws1 = wb.active
ws1.title = "Sales Q1"
ws1.append(["Product", "Revenue", "Units"])
ws1.append(["Widget A", 15000, 300])
ws1.append(["Widget B", 22000, 410])

ws2 = wb.create_sheet("Sales Q2")
ws2.append(["Product", "Revenue", "Units"])
ws2.append(["Widget A", 18000, 360])
ws2.append(["Widget B", 25000, 490])

ws3 = wb.create_sheet("Inventory")
ws3.append(["SKU", "Stock", "Warehouse"])
ws3.append(["WGT-A", 500, "East"])
ws3.append(["WGT-B", 320, "West"])

ws4 = wb.create_sheet("Cover")
ws4["A1"] = "This is the cover sheet"

wb.save("test_workbook.xlsx")
print("test_workbook.xlsx created!")