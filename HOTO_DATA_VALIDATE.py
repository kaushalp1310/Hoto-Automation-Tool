import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import PatternFill

def process_all_sheets(master_df, ref_file):
    if master_df.empty: return "❌ Master data empty hai."
    master_df = master_df.astype(str)
    mrbts_m = master_df.drop_duplicates('MRBTS_ID').set_index('MRBTS_ID').to_dict('index')
    lnbts_m = master_df.drop_duplicates('LNBTS_ID').set_index('LNBTS_ID').to_dict('index')
    master_df['key'] = master_df['LNBTS_ID'] + "_" + master_df['LNCEL_ID']
    lncel_m = master_df.set_index('key').to_dict('index')

    wb = load_workbook(ref_file)
    red = PatternFill(start_color='FFFF0000', end_color='FFFF0000', fill_type='solid')

    for sname in wb.sheetnames:
        ws = wb[sname]
        h = {str(cell.value).strip(): i+1 for i, cell in enumerate(ws[1]) if cell.value}
        
        if sname == 'MRBTS':
            idx_id, idx_n, idx_nss = h.get('MRBTS ID'), h.get('name'), 4
            for r in range(2, ws.max_row+1):
                mid = str(ws.cell(row=r, column=idx_id).value).strip() if idx_id else ""
                if mid in mrbts_m:
                    d = mrbts_m[mid]
                    if idx_n and str(ws.cell(row=r, column=idx_n).value) != d['MRBTS(Name)']:
                        ws.cell(row=r, column=idx_n).value, ws.cell(row=r, column=idx_n).fill = d['MRBTS(Name)'], red
                    if str(ws.cell(row=r, column=idx_nss).value) != d['NSS_ID'] and d['NSS_ID'] not in ["","nan","NF"]:
                        ws.cell(row=r, column=idx_nss).value, ws.cell(row=r, column=idx_nss).fill = d['NSS_ID'], red

        elif sname == 'LNBTS':
            idx_id, idx_n = h.get('LNBTS ID'), h.get('name (User label)')
            for r in range(2, ws.max_row+1):
                lid = str(ws.cell(row=r, column=idx_id).value).strip() if idx_id else ""
                if lid in lnbts_m:
                    sahi = lnbts_m[lid]['LNBTS(Name)']
                    if str(ws.cell(row=r, column=idx_n).value) != sahi:
                        ws.cell(row=r, column=idx_n).value, ws.cell(row=r, column=idx_n).fill = sahi, red

        elif sname == 'LNCEL':
            idx_l, idx_c, idx_n = h.get('LNBTS ID'), h.get('LNCEL'), h.get('name')
            for r in range(2, ws.max_row+1):
                key = f"{str(ws.cell(row=r, column=idx_l).value).strip()}_{str(ws.cell(row=r, column=idx_c).value).strip()}"
                if key in lncel_m:
                    sahi = lncel_m[key]['LNCEL(Name)']
                    if str(ws.cell(row=r, column=idx_n).value) != sahi:
                        ws.cell(row=r, column=idx_n).value, ws.cell(row=r, column=idx_n).fill = sahi, red

        elif sname == 'Commercial Radiation':
            for r in range(2, ws.max_row+1):
                mid = str(ws.cell(row=r, column=6).value).strip()
                if mid in mrbts_m:
                    d = mrbts_m[mid]
                    if str(ws.cell(row=r, column=7).value) != d['MRBTS(Name)']:
                        ws.cell(row=r, column=7).value, ws.cell(row=r, column=7).fill = d['MRBTS(Name)'], red
                    if str(ws.cell(row=r, column=10).value) != d['NSS_ID'] and d['NSS_ID'] not in ["","nan","NF"]:
                        ws.cell(row=r, column=10).value, ws.cell(row=r, column=10).fill = d['NSS_ID'], red

    wb.save("Refernce_Data_Update.xlsx")
    return "✅ Refernce_Data_Update.xlsx created successfully."
