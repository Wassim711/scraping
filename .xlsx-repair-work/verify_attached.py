from openpyxl import load_workbook
import re

src = load_workbook(r'C:\Users\oxtek\Downloads\xiaomi_product_longdesc.xlsx')
out = load_workbook(r'outputs\01a1c101-0655-7dc3-aee2-4dacca3f1670\xiaomi_product_longdesc_corrected.xlsx')
a, b = src.active, out.active
print("Dimensions:", a.max_row, a.max_column, b.max_row, b.max_column)
assert src.sheetnames == out.sheetnames
cols = [1,2,3,4,5,6,7,8,9,10,11,12,13,17,18,19]
changes = [(i,j) for i in range(1,984) for j in cols if a.cell(i,j).value != b.cell(i,j).value]
assert not changes, changes
added = re.compile(r'<div style="text-align: center;">\n<img src="https://www\.technopro-online\.com/img/cms/img-contenu/smartphone/xiaomi/[^"]+" alt="[^"]+" style="max-width:100%;height:auto;">\n</div>\n\n')
for i in range(2,33):
    original, updated = a.cell(i,16).value, b.cell(i,16).value
    assert len(added.findall(updated)) == 3, i
    assert added.sub('',updated) == original, i
    assert not b.cell(i,14).value and not b.cell(i,15).value, i
print("Verified 31 rows, preserved source HTML and other columns, removed duplicate shorts.")
print("Style ID changes",sum(a.cell(i,j).style_id != b.cell(i,j).style_id for i in range(1,33) for j in range(1,20)))
