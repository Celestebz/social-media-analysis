import openpyxl
wb = openpyxl.load_workbook('MHL100_Social_Source_Data_20260311_v2.xlsx')
ws = wb['Customer_Voices']
good = []
buying = []
for r in ws.iter_rows(min_row=5, values_only=True):
    if not r[0]: continue
    attr = str(r[6] or "")
    if attr:
        good.append(r)
        if 'Buying' in attr or 'Influencer' in attr or 'Availability' in attr:
            buying.append(r)
print(f'Total good comments: {len(good)}')
print(f'Total buying comments: {len(buying)}')
