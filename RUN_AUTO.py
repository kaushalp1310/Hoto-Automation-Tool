import os
import shutil
import openpyxl
from openpyxl.styles import PatternFill
import dump_extractor
import HOTO_DATA_VALIDATE

# --- SETTINGS ---
INPUT_DIR = "Input_Files"
OUTPUT_DIR = "Output_Files"

def setup_folders():
    for d in [INPUT_DIR, OUTPUT_DIR]:
        if not os.path.exists(d): os.makedirs(d)

def validate_inventory_combined(master_df, inv_path):
    print(f"⚙️  Step 2: Inventory Sheet (Mapping + Automation IP + Col I Logic) processing...")
    wb = openpyxl.load_workbook(inv_path)
    red = PatternFill(start_color='FFFF0000', end_color='FFFF0000', fill_type='solid')
    
    # 1. Automation Data (Circle & OSS)
    automation_data = {
        "10.211.22.85": {"Circle": "AP", "OSS": "IE_AP1"}, "10.211.32.145": {"Circle": "AP", "OSS": "IE_AP2"},
        "10.156.49.149": {"Circle": "CHN", "OSS": "VF_CHN2"}, "10.80.246.149": {"Circle": "DEL", "OSS": "VF_DEL1"},
        "10.19.22.149": {"Circle": "GUJ", "OSS": "VF_GUJ3"}, "10.19.23.149": {"Circle": "GUJ", "OSS": "VF_GUJ4"},
        "10.209.143.149": {"Circle": "GUJ", "OSS": "VF_GUJ7"}, "10.210.62.149": {"Circle": "GUJ", "OSS": "VF_GUJ8"},
        "10.104.231.149": {"Circle": "HAR", "OSS": "VF_HAR2"}, "10.80.242.149": {"Circle": "HAR", "OSS": "HAR5"},
        "10.80.241.149": {"Circle": "HAR", "OSS": "HAR6"}, "10.148.67.85": {"Circle": "KEL", "OSS": "IE_KEL1"},
        "10.46.198.149": {"Circle": "KOL", "OSS": "VF_KOL1"}, "10.209.68.149": {"Circle": "KOL", "OSS": "VF_KOL2"},
        "10.80.243.149": {"Circle": "KOL", "OSS": "VF_KOL3"}, "10.65.164.149": {"Circle": "MUM", "OSS": "VF_MUM1"},
        "10.65.173.149": {"Circle": "MUM", "OSS": "VF_MUM3"}, "10.84.196.149": {"Circle": "MUM", "OSS": "VF_MUM4"},
        "10.209.25.149": {"Circle": "MUM", "OSS": "VF_MUM5"}, "10.6.83.149": {"Circle": "TN", "OSS": "VF_TNOSS1"},
        "10.155.70.149": {"Circle": "UPE", "OSS": "VF_UPE3"}, "10.211.47.149": {"Circle": "UPE", "OSS": "IE_UPE2"},
        "10.209.113.149": {"Circle": "UPE", "OSS": "UPEOSS7"}, "10.153.202.149": {"Circle": "UPW", "OSS": "VF_UPW1"},
        "10.211.48.149": {"Circle": "UPW", "OSS": "IE_UPW2"}, "10.211.85.149": {"Circle": "UPW", "OSS": "IE_UPW3"},
        "10.46.28.149": {"Circle": "WB", "OSS": "VF_WB3"}, "10.209.62.149": {"Circle": "WB", "OSS": "WBOSS4"},
        "10.209.191.149": {"Circle": "UPW", "OSS": "VF_UPW4"}, "10.210.126.149": {"Circle": "UPW", "OSS": "UPW06"},
        "10.210.144.149": {"Circle": "UPE", "OSS": "UPE9"}, "10.209.228.149": {"Circle": "UPE", "OSS": "UPE8"},
        "10.6.87.149": {"Circle": "TN", "OSS": "VF_TN3"}, "100.119.136.149": {"Circle": "UPE", "OSS": "UPE10"},
        "100.118.88.21": {"Circle": "MUM", "OSS": "VF_MUM6"}, "100.119.129.21": {"Circle": "CHN", "OSS": "VF_CHN3"},
        "100.119.128.21": {"Circle": "TN", "OSS": "VF_TN4"}, "100.111.161.21": {"Circle": "GUJ", "OSS": "GUJOSS10"},
        "100.111.160.21": {"Circle": "GUJ", "OSS": "GUJOSS9"}
    }

    id_map = master_df.set_index('MRBTS_ID')['MRBTS(Name)'].to_dict()
    ip_map = master_df.dropna(subset=['NSS_ID']).set_index('NSS_ID')['MRBTS(Name)'].to_dict()
    
    sheet_name = "Inventory sheet"
    if sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        for r in range(2, ws.max_row + 1):
            # --- 1. Nodename Mapping (Col C/E -> Col D) ---
            m_id = str(ws.cell(row=r, column=3).value or "").strip()
            m_ip = str(ws.cell(row=r, column=5).value or "").strip()
            sahi_name = ip_map.get(m_ip) or id_map.get(m_id)
            if sahi_name and sahi_name != "NF":
                target_cell = ws.cell(row=r, column=4)
                if str(target_cell.value).strip() != sahi_name:
                    target_cell.value = sahi_name
                    target_cell.fill = red

            # --- 2. Automation Validation (Col F -> Col B & K) ---
            auto_ip = str(ws.cell(row=r, column=6).value or "").strip()
            if auto_ip in automation_data:
                res = automation_data[auto_ip]
                # Circle (Col B)
                b_cell = ws.cell(row=r, column=2)
                if str(b_cell.value).strip() != res["Circle"]:
                    b_cell.value = res["Circle"]
                    b_cell.fill = red
                # OSS Name (Col K)
                k_cell = ws.cell(row=r, column=11)
                if str(k_cell.value).strip() != res["OSS"]:
                    k_cell.value = res["OSS"]
                    k_cell.fill = red

            # --- 3. Col I Logic (FDD/TDD Fix) ---
            i_cell = ws.cell(row=r, column=9)
            val_i = str(i_cell.value or "").upper().strip()
            
            # Agar FDD ya TDD ke alawa kuch hai
            if val_i not in ["FDD", "TDD"] and val_i != "":
                # Check for keywords: FDD, L900, L18, L21
                if any(x in val_i for x in ["FD", "FDD", "L900", "L18", "L21"]):
                    i_cell.value = "FDD"
                    i_cell.fill = red
                elif "TDD" in val_i: # Extra safety: agar TDD keyword hai toh TDD
                    i_cell.value = "TDD"
                    i_cell.fill = red
        
        output_path = os.path.join(OUTPUT_DIR, "Inventory_Updated.xlsx")
        wb.save(output_path)
        return f"✅ Inventory Output Saved: {output_path}"
    return "❌ Sheet 'Inventory sheet' missing."

def main():
    setup_folders()
    print("="*60 + "\n🚀 NOKIA AUTOMATION TOOL (RED MARKING + COL I LOGIC)\n" + "="*60)
    master_data = dump_extractor.extract_universal_hierarchy_final()
    if master_data.empty: return

    # Reference Task
    ref = next((f for f in os.listdir(INPUT_DIR) if 'reference' in f.lower() and f.endswith('.xlsx')), None)
    if ref:
        HOTO_DATA_VALIDATE.process_all_sheets(master_data, os.path.join(INPUT_DIR, ref))
        if os.path.exists("Refernce_Data_Update.xlsx"):
            shutil.move("Refernce_Data_Update.xlsx", os.path.join(OUTPUT_DIR, "Refernce_Data_Update.xlsx"))
            print(f"✅ Reference Output Saved: {OUTPUT_DIR}/Refernce_Data_Update.xlsx")

    # Inventory Task
    inv = next((f for f in os.listdir(INPUT_DIR) if 'inventory' in f.lower() and f.endswith('.xlsx')), None)
    if inv:
        print(validate_inventory_combined(master_data, os.path.join(INPUT_DIR, inv)))

    print("\n" + "="*60 + "\n🎯 ALL FILES PROCESSED SUCCESSFULLY!\n" + "="*60)
    input("Press Enter to Exit...")

if __name__ == "__main__":
    main()
