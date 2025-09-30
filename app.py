import re
import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side, numbers
import streamlit as st
from io import BytesIO
import pandas as pd

# ----------- Parsing Logic ------------ 
def parse_expenses(text):

    data = {}
    current_date = None
    for line in text.splitlines():
        line = line.strip()
        if not line:
            continue

            # Detect date
        if re.match(r"\d{2}/\d{2}/\d{4}", line):
            current_date = line
            data[current_date] = []
        elif "-" in line and current_date:
            parts = line.rsplit("-", 1)
            item = parts[0].strip()
            price = int(re.sub(r"\D", "", parts[1]))
            
            # match quantity if present
            match = re.search(r"\b(\d+)\b", item)
            qty = int(match[1]) if match else 1
            item = re.sub(r"\b\d+\b", "", item).strip()
            
            # Append to current date
            data[current_date].append((item, qty, price))
    return data

# ------ Excel Generation Logic ------
def generate_excel(data):
    # Create workbook and sheet
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Expenses"
    
    thin_border = Border(
        left=Side(style="thin"), 
        right=Side(style="thin"), 
        top=Side(style="thin"), 
        bottom=Side(style="thin")
    )

    row = 1
    grand_total = 0

    # Write headers and data
    for date, items in data.items():
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=3) # Merge date cells
        ws.cell(row=row, column=1, value=date).font = Font(bold=True) # Date header
        ws.cell(row=row, column=1).alignment = Alignment(horizontal="center") # Alignment
        row += 1

        ws.cell(row=row, column=1, value="Item").font = Font(bold=True) # Column header(item)
        ws.cell(row=row, column=2, value="Quantity").font = Font(bold=True) # Column header(quantity)
        ws.cell(row=row, column=3, value="Price").font = Font(bold=True) # Column header(price)
        row += 1

        # Calculate subtotal
        subtotal = 0
        for item, qty, price in items:
            ws.cell(row=row, column=1, value=item).border = thin_border
            ws.cell(row=row, column=2, value=qty).alignment = Alignment(horizontal="center")
            ws.cell(row=row, column=3, value=price).border = thin_border
            price_cell = ws.cell(row=row, column=3, value=price)
            price_cell.number_format = numbers.FORMAT_NUMBER_COMMA_SEPARATED1  # 1,000 style
            price_cell.alignment = Alignment(horizontal="right")
            price_cell.border = thin_border
            subtotal += price 
            row += 1

        ws.cell(row=row, column=2, value="Subtotal").font = Font(bold=True)
        ws.cell(row=row, column=3, value=subtotal).font = Font(bold=True)
        row += 2

        grand_total += subtotal

    ws.cell(row=row, column=2, value="TOTAL").font = Font(bold=True)
    ws.cell(row=row, column=3, value=grand_total).font = Font(bold=True)

    # Save to memory
    buffer = BytesIO()
    wb.save(buffer)
    buffer.seek(0)
    return buffer

# ---------------- GUI ----------------
st.title("Bookkeeping Expense Parser")
st.write("Paste your expense text below:")

text_input = st.text_area("Expenses", height=300)


# ----------- Preview Section ------------
if st.button("Preview Parsed Data"):
    if text_input.strip():
        data = parse_expenses(text_input)
        
        # Flatten data for display
        preview_rows = []
        grand_total = 0
        for date, items in data.items():
            for item, qty, price in items:
                preview_rows.append({
                    "Date": date, 
                    "Item": item, 
                    "Quantity": qty, 
                    "Price": price})
                grand_total += price
                
        # Add total at the end of the Dataframe
        preview_rows.append({
            "Date": None, 
            "Item": "TOTAL", 
            "Quantity": None, 
            "Price": grand_total })
        
        
        # Display in dataframe
        df = pd.DataFrame(preview_rows)
        
        df_style = df.style.format({
            "Price": "₦{:,.2f}",
            "Quantity": "{:,.0f}"
        }).highlight_max(
            subset=["Price"], color="lightgreen"
        )
        
        df["Quantity"] = pd.to_numeric(df["Quantity"], errors="coerce") # Ensure correct dtypes for Quantity
        df["Price"] = pd.to_numeric(df["Price"], errors="coerce") # Ensurecorrect dtype for Price
        
        # Save df in session state
        st.session_state["expense_df"] = df
        
        # <--Preview section-->
        st.subheader("Expense Preview")
        st.dataframe(df_style, use_container_width=True)
    else:
        st.error("Please paste your expense text first.")



# ------ File Upload / Create Section ------

st.subheader("Upload Expense File or Generate New File")
uploaded_file = st.file_uploader("Choose an Excel file [ Leave empty to create new]", type=["xlsx"])

if st.button("Save Excel"):
    df = st.session_state.get("expense_df")  # retrieve saved df
    
    if df is None:
        st.error("No data available to save.")
    elif text_input.strip():
            data = parse_expenses(text_input)
            excel_file = generate_excel(data)
        
        
            if uploaded_file is not None:
                # Load existing file
                existing_wb = openpyxl.load_workbook(uploaded_file)
                ws = existing_wb.active
                
                # Find last row of uploaded file
                last_row = ws.max_row + 2
                
                # Write new data block at bottom
                for date, items in data.items():
                    ws.merge_cells(start_row=last_row, start_column=1, end_row=last_row, end_column=3)
                    ws.cell(row=last_row, column=1, value=date).font = Font(bold=True)
                    ws.cell(row=last_row, column=1).alignment = Alignment(horizontal="center")
                    last_row += 1

                    ws.append(["Item", "Quantity", "Price"])
                    last_row += 1

                    subtotal = 0
                    for item, qty, price in items:
                        ws.append([item, qty, price])
                        subtotal += price
                        last_row += 1

                    ws.append(["Subtotal", "", subtotal])
                    ws.cell(row=last_row, column=1).font = Font(bold=True)
                    ws.cell(row=last_row, column=3).font = Font(bold=True)
                    last_row += 2

                # Save updated file
                buffer = BytesIO()
                existing_wb.save(buffer)
                buffer.seek(0)

                # Write updated data to uploaded file
                st.success("File updated with new expenses")
                st.balloons()   # fun effect after success
                st.download_button(
                    label="Download Updated Excel",
                    data=buffer,
                    file_name=uploaded_file.name,
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )
            
            # New file download button
            else:
                st.success("New Excel file created as expenses.xlsx")
                st.balloons()   # fun effect after success
                st.download_button(
                    label="Download Excel",
                    data=excel_file,
                    file_name="expenses.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )
    else:
        st.error("Please paste your expense text first.")
