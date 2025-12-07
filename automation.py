import openpyxl

inv_file = openpyxl.load_workbook('inventory.xlsx')
product_list = inv_file["Sheet1"]

products_per_supplier = {}

for product_row in range(2, product_list.max_row +1):

    category = product_list.cell(product_row,3).value
    
    quantity = product_list.cell(product_row,4).value

    if category in products_per_supplier:
        products_per_supplier[category] += 1
    else:
        products_per_supplier[category] = 1

for item in products_per_supplier.items():
    print(item)

