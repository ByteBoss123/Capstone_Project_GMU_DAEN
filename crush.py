import xlwings as xw

def update_crush_targets_precise():
    print("--- Updating Case Targets in Crush_Calculator ---")
    try:
        wb = xw.books.active
        
        # 1. Map goals from all MRP sheets (AVG: GOAL is Index 13)
        mrp_goals = {}
        for sn in ['Class1_MRP', 'Class2_MRP', 'Class3_MRP', 'Class4_MRP']:
            if sn in [s.name for s in wb.sheets]:
                data = wb.sheets[sn].range("A2").expand().value
                if data:
                    for row in data:
                        if row and row[0]:
                            mrp_goals[str(row[0]).strip().upper()] = row[13]

        # 2. Access the Crush_Calculator sheet
        ws = wb.sheets['Crush_Calculator']

        # 3. Precision Mapping based on your layout:
        # Section 1 (Whites): Names L1:S1 -> Targets Row 14
        # Section 2 (Reds):   Names L16:T16 -> Targets Row 28
        mapping_configs = [
            {"name_rng": "L1:S1", "target_row": 14},
            {"name_rng": "L16:T16", "target_row": 28}
        ]

        for config in mapping_configs:
            wine_names = ws.range(config["name_rng"]).value
            target_row = config["target_row"]
            
            # L is the 12th column in Excel
            start_col = 12 
            
            for i, name in enumerate(wine_names):
                if name:
                    clean_name = str(name).strip().upper()
                    # Find the corresponding cell in the target row
                    target_cell = ws.range(target_row, start_col + i)
                    
                    if clean_name in mrp_goals:
                        target_cell.value = mrp_goals[clean_name]
                    else:
                        target_cell.value = 0
                        print(f"Note: '{name}' not found in MRP results. Set to 0.")

        # 4. Force Recalculation
        # This ensures the Tonnage formulas in Column V update immediately
        ws.api.Calculate()
        
        print("--- SUCCESS: Row 14 and Row 28 Targets Updated ---")

    except Exception as e:
        import traceback
        traceback.print_exc()
        print(f"!!! Error: {e}")

if __name__ == "__main__":
    update_crush_targets_precise()