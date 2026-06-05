import streamlit as st
import pandas as pd
import random
import io

# =========================================================
# PAGE SETUP
# =========================================================
st.set_page_config(page_title="Produce Allocation App", page_icon="🧡", layout="wide")

st.title("🧡 Produce Order Allocation")
st.markdown("Upload your files and specify your sheet names below to generate the Robinhood Produce Allocation report.")
st.divider()

# =========================================================
# USER CONFIGURATION & UI LAYOUT
# =========================================================

# STEP 1: Upload Agencies
st.subheader("Step 1: Upload Agencies to Allocate")
col1, col2 = st.columns([2, 1])
with col1:
    agency_file = st.file_uploader("Upload Agency Excel file", type=['xlsx'], key="agency")
with col2:
    agency_sheet = st.text_input("Agency Sheet Name", value="Agency")

# STEP 2: Upload Menu
st.subheader("Step 2: Upload Menu")
col3, col4 = st.columns([2, 1])
with col3:
    menu_file = st.file_uploader("Upload Menu Rules Excel file", type=['xlsx'], key="menu")
with col4:
    menu_sheet = st.text_input("Menu Sheet Name", value="Menu")

# STEP 3: Upload Produce Inventory
st.subheader("Step 3: Upload Produce Inventory")
col5, col6 = st.columns([2, 1])
with col5:
    inventory_file = st.file_uploader("Upload Produce Inventory Excel file", type=['xlsx'], key="inv")
with col6:
    inventory_sheet = st.text_input("Inventory Sheet Name", value="IOH Summary")

# STEP 4: Output Configuration
st.subheader("Step 4: Output Settings")
col7, col8 = st.columns(2)
with col7:
    source_of_food = st.selectbox("Source of Food (Cell A1)", options=["GRANTS PUR", "USDA TEFAP", "PRODUCE"])
with col8:
    output_filename = st.text_input("Output File Name", value="Final_Produce_Orders.xlsx")
    if not output_filename.endswith(".xlsx"):
        output_filename += ".xlsx"

st.divider()

# =========================================================
# EXECUTION BLOCK
# =========================================================
if st.button("🚀 Run Produce Allocation", type="primary"):
    
    if not all([agency_file, menu_file, inventory_file]):
        st.error("⚠️ Please upload all three Excel files before running.")
    else:
        with st.spinner("Executing Allocation and Robinhood rebalancing..."):
            try:
                # --- 1. LOAD DATASETS (Now using user-defined sheet names) ---
                agencies = pd.read_excel(agency_file, sheet_name=agency_sheet)  
                menu_rules = pd.read_excel(menu_file, sheet_name=menu_sheet)  
                inventory_original = pd.read_excel(inventory_file, sheet_name=inventory_sheet)
                inventory = inventory_original.copy()

                # Clean up formatting
                inventory.columns = inventory.columns.str.strip()
                if 'Category' in inventory.columns:
                    inventory['Category'] = inventory['Category'].str.strip()
                agencies.columns = agencies.columns.str.strip()

                item_to_category = dict(zip(inventory['Description/Pack Size'], inventory['Category']))

                # --- 2. DEFINITIONS & RECIPES ---
                name_map = {'Low': 'Low Variety Menus', 'Med': 'Med Variety Menus', 'High': 'High Variety Menus'}
                type_map = {'Xsml': 'x small', 'Sml': 'small', 'Med': 'Medium', 'Lrg': 'Large', 'Xlrg': 'x large'}

                breakdown_rules = {
                    4:  {'Vegetables': 2, 'Fruit': 2},
                    7:  {'Vegetables': 4, 'Fruit': 3},
                    12: {'Vegetables': 8, 'Fruit': 4}
                }
                info_columns = ['Agency Name', 'Agency ID', 'Menu Size', 'Variety Target', 'Max Volume Allowed']

                # --- 3. PHASE 1 & 2: INITIAL ALLOCATION ---
                final_orders = []
                
                # Safety check for required columns
                if 'Name' not in agencies.columns: agencies.rename(columns={agencies.columns[0]: 'Name'}, inplace=True)
                if 'Agency_Id' not in agencies.columns: agencies.rename(columns={agencies.columns[1]: 'Agency_Id'}, inplace=True)

                for _, agency in agencies.iterrows():
                    agency_name = agency.get('Name', 'Unknown')
                    agency_id = agency.get('Agency_Id', 'Unknown')
                    menu_size_str = str(agency.get('Menu Size', ''))
                    
                    if '/' not in menu_size_str: continue
                    prefix, suffix = menu_size_str.split('/')
                    
                    rule = menu_rules[(menu_rules['Menu Name'] == name_map.get(prefix)) & 
                                      (menu_rules['Menu Type'] == type_map.get(suffix))]
                    if rule.empty: continue
                    
                    variety_needed = int(rule.iloc[0]['Variety'])
                    volume_max = int(rule.iloc[0]['Volume']) 
                    
                    agency_selection = []
                    order_row = {
                        'Agency Name': agency_name,
                        'Agency ID': agency_id,
                        'Menu Size': menu_size_str,
                        'Variety Target': variety_needed,
                        'Max Volume Allowed': volume_max
                    }
                    
                    recipe = breakdown_rules.get(variety_needed, {'Vegetables': 0, 'Fruit': 0})
                    
                    # PHASE 1
                    for category_name, count_to_pick in recipe.items():
                        eligible = inventory[(inventory['Category'] == category_name) & 
                                             (inventory['Quantity Available'] >= 2) &
                                             (~inventory['Description/Pack Size'].isin(agency_selection))]
                        num_to_take = min(len(eligible), count_to_pick)
                        if num_to_take > 0:
                            picks = eligible.sample(n=num_to_take)
                            for idx, item in picks.iterrows():
                                desc = item['Description/Pack Size']
                                actual_amount = min(volume_max, item['Quantity Available'])
                                order_row[desc] = actual_amount
                                agency_selection.append(desc)
                                inventory.at[idx, 'Quantity Available'] -= actual_amount

                    # PHASE 2
                    current_count = len(agency_selection)
                    if current_count < variety_needed:
                        items_missing = variety_needed - current_count
                        sub_pool = inventory[(inventory['Quantity Available'] >= 2) &
                                             (~inventory['Description/Pack Size'].isin(agency_selection))]
                        if len(sub_pool) > 0:
                            num_to_sub = min(len(sub_pool), items_missing)
                            sub_picks = sub_pool.sample(n=num_to_sub)
                            for idx, item in sub_picks.iterrows():
                                desc = item['Description/Pack Size']
                                actual_amount = min(volume_max, item['Quantity Available'])
                                order_row[desc] = actual_amount
                                agency_selection.append(desc)
                                inventory.at[idx, 'Quantity Available'] -= actual_amount

                    final_orders.append(order_row)

                # --- 4. PHASE 3: TARGETED MODERATION STEALING ---
                for order in final_orders:
                    variety_needed = order['Variety Target']
                    my_items = [k for k in order.keys() if k not in info_columns and order[k] > 0]
                    current_variety = len(my_items)

                    if current_variety < variety_needed:
                        recipe = breakdown_rules.get(variety_needed, {'Vegetables': 0, 'Fruit': 0})
                        my_category_counts = {'Vegetables': 0, 'Fruit': 0}
                        
                        for item in my_items:
                            cat = item_to_category.get(item)
                            if cat in my_category_counts:
                                my_category_counts[cat] += 1
                                
                        for target_cat in ['Vegetables', 'Fruit']:
                            while my_category_counts.get(target_cat, 0) < recipe.get(target_cat, 0) and current_variety < variety_needed:
                                best_donor, best_item, highest_qty_found = None, None, -1
                                
                                for donor_order in final_orders:
                                    if donor_order['Agency ID'] == order['Agency ID']: continue 
                                    
                                    donor_max_vol = donor_order['Max Volume Allowed']
                                    donor_items = [k for k in donor_order.keys() if k not in info_columns and donor_order[k] > 0]
                                    donor_variety_target = donor_order['Variety Target']
                                    
                                    if donor_max_vol not in [25, 15, 7]: continue
                                    if len(donor_items) < donor_variety_target: continue
                                    
                                    if donor_max_vol == 25: floor_limit = 10
                                    elif donor_max_vol == 15: floor_limit = 7
                                    elif donor_max_vol == 7: floor_limit = 4
                                    else: continue
                                    
                                    for d_item in donor_items:
                                        item_qty = donor_order[d_item]
                                        if item_to_category.get(d_item) == target_cat and d_item not in my_items:
                                            if (item_qty - 2) >= floor_limit:
                                                if item_qty > highest_qty_found:
                                                    highest_qty_found = item_qty
                                                    best_donor = donor_order
                                                    best_item = d_item
                                
                                if best_donor and best_item:
                                    best_donor[best_item] -= 2   
                                    order[best_item] = 2         
                                    my_items.append(best_item)
                                    my_category_counts[target_cat] += 1
                                    current_variety += 1
                                else:
                                    break 

                # --- 5. PREP FOR FORMATTED EXCEL OUTPUT ---
                # Identify all unique items that were allocated
                all_allocated_items = []
                for o in final_orders:
                    for k in o.keys():
                        if k not in info_columns and o[k] > 0 and k not in all_allocated_items:
                            all_allocated_items.append(k)

                # Build metadata matching the allocation script logic
                item_metadata = []
                for item_desc in all_allocated_items:
                    # Get original qty and info from original inventory
                    orig_row = inventory_original[inventory_original['Description/Pack Size'] == item_desc]
                    orig_qty = orig_row.iloc[0]['Quantity Available'] if not orig_row.empty else 0
                    item_no = orig_row.iloc[0]['Item #'] if not orig_row.empty and 'Item #' in orig_row.columns else ""
                    weight = orig_row.iloc[0]['Weight'] if not orig_row.empty and 'Weight' in orig_row.columns else 0
                    
                    total_allocated = sum(order.get(item_desc, 0) for order in final_orders)
                    
                    item_metadata.append({
                        'desc': item_desc,
                        'no': item_no,
                        'weight': weight,
                        'original_qty': orig_qty,
                        'sum': total_allocated
                    })

                num_items = len(item_metadata)
                padded_cols_count = max(0, 45 - num_items)

                # Formatting Arrays
                r8_headers = ["Agency Name", "TYPE", "Agency ID", "Menu Size", "Variety Target", "Max Vol", "Total Cases", "", ""] + \
                             [item['desc'] for item in item_metadata] + \
                             [0] * padded_cols_count + \
                             ["TOTAL CASES"]

                r9_available = ["Available Quantity", "", "", "", "", "", "", "", ""] + \
                               [item['original_qty'] for item in item_metadata] + \
                               [0] * padded_cols_count + \
                               [""]

                r10_separator = ["**** FIRST ROW ****", "", "", "", "", "", "", "", ""] + [""] * 45 + [""]

                top_rows = [
                    [source_of_food, "", "", "", "", "", "", "", ""] + [i+1 for i in range(45)] + [""],
                    ["Total Allocated", "", "", "", "", "", "", "", ""] + [item['sum'] for item in item_metadata] + [0] * padded_cols_count + [""],
                    ["PRODUCE ALLOC", "", "", "", "", "", "", "", ""] + [""] * 45 + [""],
                    ["PRICE", "", "", "", "", "", "", "", ""] + [""] * 45 + [""],
                    ["NUMBER OF CASES TO ALLOCATE", "", "", "", "", "", "", "", ""] + [item['original_qty'] for item in item_metadata] + [0] * padded_cols_count + [""],
                    ["WEIGHT", "", "", "", "", "", "", "", ""] + [item['weight'] for item in item_metadata] + [0] * padded_cols_count + [""],
                    ["ITEM #", "", "", "", "", "", "", "", ""] + [item['no'] for item in item_metadata] + [0] * padded_cols_count + [""]
                ]

                agency_data_rows = []
                for order in final_orders:
                    agency_cases_total = sum(order.get(item['desc'], 0) for item in item_metadata)
                    
                    row_data = [
                        order['Agency Name'], 
                        "P",  # Assuming pantry by default for produce
                        order['Agency ID'], 
                        order['Menu Size'], 
                        order['Variety Target'], 
                        order['Max Volume Allowed'], 
                        agency_cases_total,
                        0, 0 
                    ]
                    
                    for item in item_metadata:
                        row_data.append(order.get(item['desc'], 0))
                    
                    row_data.extend([0] * padded_cols_count)
                    row_data.append(agency_cases_total)
                    agency_data_rows.append(row_data)

                grand_total_cases = sum(item['sum'] for item in item_metadata)
                summary_totals = [0, 0, "", "", "", "", "", "", ""] + [item['sum'] for item in item_metadata] + [0] * padded_cols_count + [grand_total_cases]
                summary_indices = [""] * 9 + [i+1 for i in range(45)] + [""]

                # --- WRITE EXCEL ---
                output_buffer = io.BytesIO()
                writer = pd.ExcelWriter(output_buffer, engine='xlsxwriter')
                workbook = writer.book
                worksheet = workbook.add_worksheet("Produce Allocation")

                # Xlsxwriter Formatting details
                header_fmt = workbook.add_format({'bold': True, 'border': 1, 'bg_color': '#D9EAD3', 'align': 'center'})
                vertical_fmt = workbook.add_format({'bold': True, 'border': 1, 'rotation': 90, 'align': 'center', 'valign': 'vcenter'})
                red_qty_fmt = workbook.add_format({'font_color': 'red', 'bold': True, 'align': 'center'})
                bold_fmt = workbook.add_format({'bold': True})

                for r_idx, r_data in enumerate(top_rows):
                    worksheet.write_row(r_idx, 0, r_data)
                for c_idx, val in enumerate(r8_headers):
                    worksheet.write(7, c_idx, val, header_fmt if (c_idx < 9 or c_idx == 54) else vertical_fmt)
                for c_idx, val in enumerate(r9_available):
                    worksheet.write(8, c_idx, val, red_qty_fmt if (9 <= c_idx < 54) else bold_fmt)
                worksheet.write_row(9, 0, r10_separator, bold_fmt)

                for r_idx, r_data in enumerate(agency_data_rows):
                    current_row = 10 + r_idx
                    worksheet.write_row(current_row, 0, r_data)
                    worksheet.write(current_row, 54, r_data[54], bold_fmt) 

                start_bottom_row = 10 + len(final_orders)
                worksheet.write_row(start_bottom_row + 1, 0, summary_totals, bold_fmt)   
                worksheet.write_row(start_bottom_row + 4, 0, summary_indices, bold_fmt)  

                worksheet.set_column('A:A', 35) 
                worksheet.set_column('G:G', 15, bold_fmt)
                worksheet.set_column(9, 53, 6)             
                worksheet.set_column(54, 54, 15, bold_fmt) 

                writer.close()
                output_buffer.seek(0)
                
                # --- RENDER SUCCESS ---
                st.success("✅ Produce Reallocation complete & File formatted successfully!")
                st.download_button(
                    label="⬇️ Download Formatted Excel Output",
                    data=output_buffer,
                    file_name=output_filename,
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )
            
            except ValueError as e:
                st.error(f"⚠️ Excel Data Error: Double check your sheet names! {e}")
            except Exception as e:
                st.error(f"❌ An unexpected error occurred: {e}")