import pandas as pd
import os
import csv

def extract_universal_hierarchy_final():
    targets = None
    ref_file = next((f for f in os.listdir('.') if 'reference' in f.lower() and f.endswith('.xlsx')), None)
    if ref_file:
        try:
            df_ref = pd.read_excel(ref_file)
            for col in df_ref.columns:
                if 'MRBTS' in col.upper():
                    targets = [str(x).strip() for x in df_ref[col].unique() if pd.notna(x)]
                    break
        except: pass

    mrbts_map, lnbts_map, cell_rows = {}, {}, []
    dump_files = [f for f in os.listdir('.') if 'POST_DUMP' in f.upper() and f.endswith('.csv')]
    
    for file in dump_files:
        print(f"📖 Scanning Dump: {file}...")
        try:
            with open(file, 'r', encoding='utf-8', errors='ignore') as f:
                reader = csv.reader(f)
                next(reader); next(reader)
                for row in reader:
                    if len(row) < 25: continue
                    check_sets = [{'dn': 1, 'n': 2, 'bn': 3, 'nss': 4}, {'dn': 6, 'n': 7, 'bn': 8, 'nss': 9}, {'dn': 11, 'n': 12, 'bn': 13, 'nss': 14}]
                    for s in check_sets:
                        dn_m = row[s['dn']]
                        if 'MRBTS-' in dn_m and 'LNBTS-' not in dn_m:
                            mid = dn_m.split('MRBTS-')[-1].split('/')[0]
                            if targets is None or mid in targets:
                                mrbts_map[mid] = {'n': row[s['n']], 'bn': row[s['bn']], 'nss': row[s['nss']].strip() if len(row) > s['nss'] else ""}
                    dn_l = row[16]
                    if 'LNBTS-' in dn_l and 'LNCEL-' not in dn_l:
                        lid = dn_l.split('LNBTS-')[-1].split('/')[0]
                        lnbts_map[lid] = {'n': row[17], 'en': row[18]}
                    dn_c = row[21]
                    if 'LNCEL-' in dn_c:
                        mid = dn_c.split('MRBTS-')[-1].split('/')[0]
                        if targets is None or mid in targets:
                            lid = dn_c.split('LNBTS-')[-1].split('/')[0]
                            cid = dn_c.split('LNCEL-')[-1].split('/')[0]
                            cell_rows.append({'mid': mid, 'lid': lid, 'cid': cid, 'cn': row[23]})
        except: continue

    final_output = []
    for cell in cell_rows:
        m = mrbts_map.get(cell['mid'], {'n': 'NF', 'bn': 'NF', 'nss': ''})
        l = lnbts_map.get(cell['lid'], {'n': 'NF', 'en': 'NF'})
        final_output.append({'MRBTS_ID': cell['mid'], 'LNBTS_ID': cell['lid'], 'LNCEL_ID': cell['cid'], 'MRBTS(Name)': m['n'], 'NSS_ID': m['nss'], 'LNBTS(Name)': l['n'], 'LNCEL(Name)': cell['cn']})
    return pd.DataFrame(final_output).drop_duplicates()
