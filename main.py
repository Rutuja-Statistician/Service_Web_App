import io
import sys
import time
import pytz
import pandas as pd
import streamlit as st
from datetime import datetime
from streamlit_gsheets import GSheetsConnection
import gspread
from google.oauth2.service_account import Credentials
import smtplib
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.application import MIMEApplication
import numpy as np

# To create connection
def get_gsheet_conn():

    creds_dict = {
        "type": st.secrets["connections"]["gsheets"]["type"],
        "project_id": st.secrets["connections"]["gsheets"]["project_id"],
        "private_key_id": st.secrets["connections"]["gsheets"]["private_key_id"],
        "private_key": st.secrets["connections"]["gsheets"]["private_key"],
        "client_email": st.secrets["connections"]["gsheets"]["client_email"],
        "client_id": st.secrets["connections"]["gsheets"]["client_id"],
        "auth_uri": st.secrets["connections"]["gsheets"]["auth_uri"],
        "token_uri": st.secrets["connections"]["gsheets"]["token_uri"],
    }

    scopes = [
        "https://www.googleapis.com/auth/spreadsheets",
        "https://www.googleapis.com/auth/drive"
    ]

    creds = Credentials.from_service_account_info(creds_dict, scopes=scopes)
    client = gspread.authorize(creds)
    return client

def connect_gsheet():
    try:
        # Google sheet Connection  
        client = get_gsheet_conn()
        SPREADSHEET_ID = "1XlKbbbdJ3ySHwDxm_liTTOQf1QhliJHsFFdIz_r-CDY"
        spreadsheet = client.open_by_key(SPREADSHEET_ID)
        print("Connection successful...!!!")
        return spreadsheet
    except Exception as e:
        print(f"Unable to connect google sheet: {e}")
        show_popup(f"Unable to connect google sheet: {e}", type="error")
        

def show_popup(message, type = "success"):
    if type == "success":
        st.toast(f"✅ {message}")
    elif type == "error" :
        st.toast(f"❌ {message}")
    elif type == "warning":
        st.toast(f"⚠️ {message}")
    elif type == "info":
        st.toast(f"ℹ️ {message}")

def upload_norms_data(file):
    try:
        spreadsheet = connect_gsheet()
        norms_data = pd.read_excel(file)

        if norms_data.empty:
            show_popup("No data found in uploaded Excel file!", type="warning")
            return

        # Normalize column names
        norms_data.columns = norms_data.columns.str.lower().str.replace(" ", "_").str.strip()

        # Validate required columns
        required_cols = ["status", "norms", "number", "team"]
        missing_cols = [col for col in required_cols if col not in norms_data.columns]
        
        if missing_cols:
            raise KeyError(f"Missing required column(s): {', '.join(missing_cols)}")

        # Open or create worksheet dynamically based on dataset dimensions
        try:
            normsData_worksheet = spreadsheet.worksheet("Norms_Data")
        except gspread.WorksheetNotFound:
            normsData_worksheet = spreadsheet.add_worksheet(
                title="Norms_Data", 
                rows=len(norms_data) + 100, 
                cols=len(norms_data.columns) + 5
            )

        # Clear existing content
        normsData_worksheet.clear()

        # Prepare data matrix
        data_to_write = [norms_data.columns.tolist()] + norms_data.fillna("").astype(str).values.tolist()

        # Fixed: Standard gspread update call requiring explicit 'range_name'
        normsData_worksheet.update("A1", data_to_write)
        show_popup("Data stored in the main database!", type="success")

    except Exception as e:
        print(f"Error while uploading norms data: {e}")
        show_popup(f"Error while uploading norms data: {e}", type="error")

# def calculate_working_days_age(start_dates, end_dates, holidays_list):

#     # Standardize input dates to datetime format
#     start_series = pd.to_datetime(start_dates)
#     end_series = pd.to_datetime(end_dates)
    
#     # Standardize holiday list to DatetimeIndex
#     holiday_index = pd.to_datetime(holidays_list)
    
#     age_list = []
    
#     for start, end in zip(start_series, end_series):
#         if pd.isna(start) or pd.isna(end) or start > end:
#             age_list.append(None)
#             continue
            
#         # Generate working days range (Mon-Sat, excluding holidays)
#         bus_days = pd.bdate_range(
#             start=start, 
#             end=end, 
#             freq='C',  # Custom business day
#             weekmask='Mon Tue Wed Thu Fri Sat', 
#             holidays=holiday_index
#         )
        
#         # Subtract 1 so same-day transactions evaluate to 0 days elapsed
#         age_list.append(max(0, len(bus_days) - 1))
        
#     return pd.Series(age_list, index=start_series.index)

# def func1(raw_file):
#     try:
#         spreadsheet = connect_gsheet()

#         # Open or create the worksheet
#         try:
#             detailData_worksheet = spreadsheet.worksheet("Detailed_Data")
#         except gspread.WorksheetNotFound:
#             detailData_worksheet = spreadsheet.add_worksheet("Detailed_Data", rows=5000, cols=30)
            
#         # Clear existing data and write fresh
#         detailData_worksheet.clear()

#         data = pd.read_excel(raw_file)
#         data.columns = data.columns.str.lower().str.replace(" ","_").str.replace(".", "_").str.strip()
#         # To select the subset of the dataframe from the complete data
#         selected_columns = ["service_id","customer_name","company_name","circle", "customer_type", "call_date", "status_updated_date", "status_code","phone1","provider_phone1"]
#         data = data[selected_columns]
#         data["service_id"] = data["service_id"].astype(str)

#         # 1. Fetch holidays from Google Sheets
#         try:
#             holiday_worksheet = spreadsheet.worksheet("Holiday_List")
#             holiday_df = pd.DataFrame(holiday_worksheet.get_all_records())
#             holiday_df.columns = holiday_df.columns.str.lower().str.strip()
#             holidays = pd.to_datetime(holiday_df["date"]).tolist()
#         except Exception as holiday_err:
#             print(f"Warning: Could not fetch holidays, proceeding without them: {holiday_err}")
#             holidays = []

#         # 2. Normalize dates
#         data["call_date"] = pd.to_datetime(data["call_date"]).dt.normalize()
#         data["status_updated_date"] = pd.to_datetime(data["status_updated_date"]).dt.normalize()

#         todayDate = pd.to_datetime('today').date()
#         data["today_date"] = pd.to_datetime(todayDate)

#         # 3. Calculate business age in days (excluding Sundays and Holidays)
#         # data["age_reg_days"] = calculate_working_days_age(
#         #     data["call_date"], 
#         #     data["today_date"], 
#         #     holidays
#         # )

#         data["age_from_call_reg"] = data["today_date"] - data["call_date"]
#         data["age_reg_days"] = data["age_from_call_reg"].dt.days 
        
#         data["age_update_days"] = calculate_working_days_age(
#             data["status_updated_date"], 
#             data["today_date"], 
#             holidays
#         )

#         # data["call_date"] = pd.to_datetime(data["call_date"]).dt.normalize()
#         # data["status_updated_date"] = pd.to_datetime(data["status_updated_date"]).dt.normalize()

#         # todayDate = pd.to_datetime('today').date()

#         # data["today_date"] = pd.to_datetime(todayDate)
#         # data["age_from_call_reg"] = data["today_date"] - data["call_date"]
#         # data["age_from_call_update"] = data["today_date"] - data["status_updated_date"]

#         # data["age_reg_days"] = data["age_from_call_reg"].dt.days 
#         # data["age_update_days"] = data["age_from_call_update"].dt.days

#         # Open or create the worksheet
#         try:
#             mainData_worksheet = spreadsheet.worksheet("main_Data")
#         except gspread.WorksheetNotFound:
#             mainData_worksheet = spreadsheet.add_worksheet("main_Data", rows=5000, cols=30)
            
#         # Clear existing data and write fresh
#         mainData_worksheet.clear()

#         if data is not None and not data.empty:
            
#             # Convert DataFrame to list of lists
#             # data_to_write = [merged_data.columns.tolist()] + merged_data.astype(str).values.tolist()
#             data_to_write = [data.columns.tolist()] + data.fillna("").astype(str).values.tolist()
#             mainData_worksheet.update(data_to_write)
            
#             show_popup("Data stored in the main database", type = "success")
#         else:
#             show_popup("No data found to add in main database...!", type = "info")


#         data = data[data["call_date"].dt.date != todayDate]
#         data = data[data["circle"].str.lower().str.strip() != "india"]

#         # status_data = pd.read_excel(statuswise_file)
#         norms_worksheet = spreadsheet.worksheet("Norms_Data")
#         norms_data = norms_worksheet.get_all_records()
#         status_data = pd.DataFrame(norms_data)

#         status_data.columns = status_data.columns.str.lower().str.strip().str.replace(" ", "_")

#         merged_data = data.merge(status_data[["status","team", "number"]], left_on= "status_code", right_on="status", how= "left")
        
#         # Adding filter on teams, choosing customer xperience
#         merged_data = merged_data[merged_data["team"].str.lower().str.strip() == "customer xperience"]
 

#         # def assign_category(row):
#         #     status = str(row["status"]).strip().lower()
#         #     num = row["number"]
#         #     if pd.isna(num): return ""
#         #     age = row["age_reg_days"] if status in ["open", "work_allocated"] else row["age_update_days"]
#         #     if pd.isna(age): return ""

#         #     if age > num: return "Red Call"
#         #     elif age == num: return "Encroaching1"
#         #     elif age == num - 1: return "Encroaching2"
#         #     return ""

#         def assign_category(row):
#             status = str(row["status"]).strip().lower()
#             num = row["number"]

#             if pd.isna(num):
#                 return ""

#             # Select correct age column
#             age = row["age_reg_days"] if status in ["open", "work_allocated"] else row["age_update_days"]

#             if pd.isna(age):
#                 return ""

#             # Special condition
#             if status in ["open_rejected_false", "open_completed_false"]:
#                 if age >= num:
#                     return "Red Call"
#                 return ""

#             # Default logic
#             if age > num:
#                 return "Red Call"
#             elif age == num:
#                 return "Encroaching1"
#             elif age == num - 1:
#                 return "Encroaching2"
#             elif age == num - 2:
#                 return "Encroaching3"
#             return ""

#         merged_data["category"] = merged_data.apply(assign_category, axis=1)
#         merged_data["red_call_flag"] = (merged_data["category"] == "Red Call").astype(int)
#         merged_data["enc1_flag"] = (merged_data["category"] == "Encroaching1").astype(int)
#         merged_data["enc2_flag"] = (merged_data["category"] == "Encroaching2").astype(int)
#         merged_data["enc3_flag"] = (merged_data["category"] == "Encroaching3").astype(int)

#         # To add 7+ and 15+ calls category
#         merged_data["age_reg_days"] = merged_data["age_from_call_reg"].dt.days.fillna(0).astype(int)
        
#         # # Correct: create boolean flag columns, cast True/False to 0/1
#         # merged_data["7+_calls"]  = ((merged_data["age_reg_days"] > 7)  & (merged_data["age_reg_days"] <= 14)).astype(int)

#         # merged_data["14+_calls"] = (merged_data["age_reg_days"] > 14).astype(int)
#         # To write data in google sheet
#         if merged_data is not None and not merged_data.empty:
            
#             # Convert DataFrame to list of lists
#             # data_to_write = [merged_data.columns.tolist()] + merged_data.astype(str).values.tolist()
#             data_to_write = [merged_data.columns.tolist()] + merged_data.fillna("").astype(str).values.tolist()
#             detailData_worksheet.update(data_to_write)
            
#             show_popup("Data stored in the database", type = "success")
#         else:
#             show_popup("No data found after filtering...!", type = "info")
#         return merged_data

#     except Exception as e:
#         print(f"Error in func1: {e}")
#         show_popup(f"Error in function is: {e}", type= "error")


# Calculating actual age between two dates without considering holidays

def func1(raw_file):
    try:
        spreadsheet = connect_gsheet()

        # Open or create the worksheet
        try:
            detailData_worksheet = spreadsheet.worksheet("Detailed_Data")
        except gspread.WorksheetNotFound:
            detailData_worksheet = spreadsheet.add_worksheet("Detailed_Data", rows=5000, cols=30)
            
        # Clear existing data and write fresh
        detailData_worksheet.clear()

        try:
            alldata_worksheet = spreadsheet.worksheet("All_Data")
        except gspread.WorksheetNotFound:
            alldata_worksheet = spreadsheet.add_worksheet("All_Data", rows=5000, cols=30)
                    
        # Clear existing data and write fresh
        alldata_worksheet.clear()

        data = pd.read_excel(raw_file)
        data.columns = data.columns.str.lower().str.replace(" ","_").str.replace(".", "_").str.strip()
        # To select the subset of the dataframe from the complete data
        selected_columns = ["service_id","customer_name","company_name","circle", "customer_type", "call_date", "status_updated_date", "status_code","phone1","provider_phone1"]
        data = data[selected_columns]
        data["service_id"] = data["service_id"].astype(str)
        data["call_date"] = pd.to_datetime(data["call_date"]).dt.normalize()
        data["status_updated_date"] = pd.to_datetime(data["status_updated_date"]).dt.normalize()

        todayDate = pd.to_datetime('today').date()

        data["today_date"] = pd.to_datetime(todayDate)
        data["age_from_call_reg"] = data["today_date"] - data["call_date"]
        data["age_from_call_update"] = data["today_date"] - data["status_updated_date"]

        data["age_reg_days"] = data["age_from_call_reg"].dt.days 
        data["age_update_days"] = data["age_from_call_update"].dt.days

        # Open or create the worksheet
        try:
            mainData_worksheet = spreadsheet.worksheet("main_Data")
        except gspread.WorksheetNotFound:
            mainData_worksheet = spreadsheet.add_worksheet("main_Data", rows=5000, cols=30)
            
        # Clear existing data and write fresh
        mainData_worksheet.clear()

        if data is not None and not data.empty:
            
            # Convert DataFrame to list of lists
            # data_to_write = [merged_data.columns.tolist()] + merged_data.astype(str).values.tolist()
            data_to_write = [data.columns.tolist()] + data.fillna("").astype(str).values.tolist()
            mainData_worksheet.update(data_to_write)
            
            show_popup("Data stored in the main database", type = "success")
        else:
            show_popup("No data found to add in main database...!", type = "info")


        data = data[data["call_date"].dt.date != todayDate]
        data = data[data["circle"].str.lower().str.strip() != "india"]

        # status_data = pd.read_excel(statuswise_file)
        norms_worksheet = spreadsheet.worksheet("Norms_Data")
        norms_data = norms_worksheet.get_all_records()
        status_data = pd.DataFrame(norms_data)

        status_data.columns = status_data.columns.str.lower().str.strip().str.replace(" ", "_")

        merged_data = data.merge(status_data[["status","team", "number"]], left_on= "status_code", right_on="status", how= "left")
        
        # # Adding filter on teams, choosing customer xperience
        # merged_data = merged_data[merged_data["team"].str.lower().str.strip() == "customer xperience"]
 

        def assign_category(row):
            status = str(row["status"]).strip().lower()
            num = row["number"]

            if pd.isna(num):
                return ""

            # Select correct age column
            age = row["age_reg_days"] if status in ["open", "work_allocated"] else row["age_update_days"]

            if pd.isna(age):
                return ""

            # Special condition
            if status in ["open_rejected_false", "open_completed_false"]:
                if age >= num:
                    return "Red Call"
                return ""

            # Default logic
            if age > num:
                return "Red Call"
            elif age == num:
                return "Encroaching1"
            elif age == num - 1:
                return "Encroaching2"
            elif age == num - 2:
                return "Encroaching3"
            return ""

        merged_data["category"] = merged_data.apply(assign_category, axis=1)
        merged_data["red_call_flag"] = (merged_data["category"] == "Red Call").astype(int)
        merged_data["enc1_flag"] = (merged_data["category"] == "Encroaching1").astype(int)
        merged_data["enc2_flag"] = (merged_data["category"] == "Encroaching2").astype(int)
        merged_data["enc3_flag"] = (merged_data["category"] == "Encroaching3").astype(int)

        # To add 7+ and 15+ calls category
        merged_data["age_reg_days"] = merged_data["age_from_call_reg"].dt.days.fillna(0).astype(int)
        
        # # Correct: create boolean flag columns, cast True/False to 0/1
        # merged_data["7+_calls"]  = ((merged_data["age_reg_days"] > 7)  & (merged_data["age_reg_days"] <= 14)).astype(int)

        # merged_data["14+_calls"] = (merged_data["age_reg_days"] > 14).astype(int)

        # 2. Convert age_reg_days to numeric
        merged_data["age_reg_days"] = pd.to_numeric(
            merged_data["age_reg_days"], errors="coerce"
        )
                
        # 3. Categorize calls
        merged_data["call_category24+"] = ""
                
        merged_data.loc[
            merged_data["age_reg_days"] > 24, "call_category24+"
        ] = "Black Call"
                
        merged_data.loc[
            merged_data["age_reg_days"] == 24, "call_category24+"
        ] = "Encroaching"
                
        # To write data in google sheet
        if merged_data is not None and not merged_data.empty:
                    
            # Convert DataFrame to list of lists
            # data_to_write = [merged_data.columns.tolist()] + merged_data.astype(str).values.tolist()
            data_to_write = [merged_data.columns.tolist()] + merged_data.fillna("").astype(str).values.tolist()
            alldata_worksheet.update(data_to_write)
                    
            show_popup("Data stored in the database", type = "success")
        else:
            show_popup("No data found after filtering...!", type = "info")

        merged_data = merged_data.drop(columns = ["call_category24+"])
        # Adding filter on teams, choosing customer xperience
        merged_data = merged_data[merged_data["team"].str.lower().str.strip() == "customer xperience"]

        # To write data in google sheet
        if merged_data is not None and not merged_data.empty:
            
            # Convert DataFrame to list of lists
            # data_to_write = [merged_data.columns.tolist()] + merged_data.astype(str).values.tolist()
            data_to_write = [merged_data.columns.tolist()] + merged_data.fillna("").astype(str).values.tolist()
            detailData_worksheet.update(data_to_write)
            
            show_popup("Data stored in the database", type = "success")
        else:
            show_popup("No data found after filtering...!", type = "info")
        return merged_data

    except Exception as e:
        print(f"Error in func1: {e}")
        show_popup(f"Error in function is: {e}", type= "error")


def callAgewise_platter():
    try:
        # 1. Connect to Google Sheets
        spreadsheet = connect_gsheet()

        maindata_ws = spreadsheet.worksheet("main_Data")
        main_data = maindata_ws.get_all_values()

        merged_data = pd.DataFrame(main_data[1:], columns=main_data[0])
        # Format Circle Names (Title Case & strip trailing spaces)
        merged_data["circle"] = merged_data["circle"].astype(str).str.strip().str.title()

        # 2. Ensure baseline tracking column is fully numeric 
        merged_data["age_reg_days"] = pd.to_numeric(merged_data["age_reg_days"], errors='coerce').fillna(0).astype(int)

        # 3. Create calculation DataFrame
        df_calc = pd.DataFrame()
        df_calc['circle'] = merged_data['circle'].replace('Nan', 'Unknown').replace('None', 'Unknown')

        # --- 7+ BUCKET CONDITIONS (7 < age_reg_days <= 14) ---
        is_7_to_14 = (merged_data["age_reg_days"] > 7) & (merged_data["age_reg_days"] <= 14)
        
        # Red Call if age_reg_days > 8
        df_calc['Red Call 7+'] = np.where(is_7_to_14 & (merged_data["age_reg_days"] > 8), 1, 0)
        # Encroaching if age_reg_days == 8
        df_calc['Encroaching 7+'] = np.where(is_7_to_14 & (merged_data["age_reg_days"] == 8), 1, 0)

        # --- 14+ BUCKET CONDITIONS (age_reg_days > 14) ---
        is_above_14 = merged_data["age_reg_days"] > 14
        
        # Red Call if age_reg_days > 15
        df_calc['Red Call 14+'] = np.where(is_above_14 & (merged_data["age_reg_days"] > 15), 1, 0)
        # Encroaching if age_reg_days == 15
        df_calc['Encroaching 14+'] = np.where(is_above_14 & (merged_data["age_reg_days"] == 15), 1, 0)

        # 4. Group by Circle and aggregate the counts
        report = df_calc.groupby('circle').sum().reset_index()

        # 5. Calculate Column Totals & Append the Summary Total Row
        totals = report.select_dtypes(include='number').sum()
        total_row = pd.DataFrame([{'circle': 'Total', **totals.to_dict()}])
        

        # Combine data with the summary row
        final_report = pd.concat([report, total_row], ignore_index=True)
        final_report = final_report.rename(columns = {"circle" : "Circle"})
        # 6. Export to Google Sheets
        try:
            worksheet = spreadsheet.worksheet("Circle_Agewise_Report")
        except Exception:
            # Create the worksheet cleanly if it doesn't exist
            worksheet = spreadsheet.add_worksheet(title="Circle_Agewise_Report", rows="100", cols="20")
            
        # Clear previous data
        worksheet.clear()
        
        # Convert everything to standard strings and upload arrays securely
        data_to_upload = [final_report.columns.tolist()] + final_report.fillna(0).astype(str).values.tolist()
        worksheet.update(data_to_upload)
        # worksheet.update('A1', data_to_upload)
        
        print("Successfully uploaded the Circle-wise Agewise report with the new age-day rules!")

    except Exception as e:
        print(f"Error in callAgewise_platter: {e}")

def circlewise_platter(merged_data):
    try:
        spreadsheet = connect_gsheet()

        merged_data1 = merged_data[merged_data["status_code"] != "TO_BE_REJECTED"]

        summary = merged_data1.groupby("circle").agg({
            "red_call_flag": "sum", "enc1_flag": "sum", "enc2_flag": "sum", "enc3_flag": "sum"
        }).reset_index()

        summary = summary.rename(columns={
            "circle": "Circle", "red_call_flag": "Red Call",
            "enc1_flag": "Encroaching1", "enc2_flag": "Encroaching2", "enc3_flag": "Encroaching3"
        })

        summary["Platter1"] = summary["Red Call"] + summary["Encroaching1"]
        summary["Platter2"] = summary["Platter1"] + summary["Encroaching2"]
        summary["Platter3"] = summary["Platter2"] + summary["Encroaching3"]

        col_order = ["Circle", "Red Call", "Encroaching1", "Platter1", "Encroaching2", "Platter2", "Encroaching3", "Platter3"]
        summary = summary[col_order]

        # Sort by Platter1 descending BEFORE adding Total row
        summary = summary.sort_values("Platter1", ascending=False).reset_index(drop=True)

        # Separate TBR data from original dataset
        tbr_data = merged_data[merged_data["status_code"] == "TO_BE_REJECTED"]

        # Aggregate TBR row
        if not tbr_data.empty:
            tbr_summary = tbr_data.agg({
                "red_call_flag": "sum",
                "enc1_flag": "sum",
                "enc2_flag": "sum",
                "enc3_flag": "sum"
            })

            tbr_row = pd.DataFrame([tbr_summary])
            tbr_row = tbr_row.rename(columns={
                "red_call_flag": "Red Call",
                "enc1_flag": "Encroaching1",
                "enc2_flag": "Encroaching2",
                "enc3_flag": "Encroaching3"
            })

            tbr_row["Platter1"] = tbr_row["Red Call"] + tbr_row["Encroaching1"]
            tbr_row["Platter2"] = tbr_row["Platter1"] + tbr_row["Encroaching2"]
            tbr_row["Platter3"] = tbr_row["Platter2"] + tbr_row["Encroaching3"]
            tbr_row["Circle"] = "TO_BE_REJECTED"

            tbr_row = tbr_row[col_order]
        else:
            tbr_row = pd.DataFrame(columns=col_order)

        # Total excluding TBR
        non_tbr_data = merged_data[merged_data["status_code"] != "TO_BE_REJECTED"]

        total_excl = non_tbr_data.agg({
            "red_call_flag": "sum",
            "enc1_flag": "sum",
            "enc2_flag": "sum",
            "enc3_flag": "sum"
        })

        total_excl_row = pd.DataFrame([total_excl])
        total_excl_row = total_excl_row.rename(columns={
            "red_call_flag": "Red Call",
            "enc1_flag": "Encroaching1",
            "enc2_flag": "Encroaching2",
            "enc3_flag": "Encroaching3"
        })

        total_excl_row["Platter1"] = total_excl_row["Red Call"] + total_excl_row["Encroaching1"]
        total_excl_row["Platter2"] = total_excl_row["Platter1"] + total_excl_row["Encroaching2"]
        total_excl_row["Platter3"] = total_excl_row["Platter2"] + total_excl_row["Encroaching3"]
        total_excl_row["Circle"] = "Total (Excl TBR)"

        total_excl_row = total_excl_row[col_order]

        # Grand Total (including everything)
        grand_total = merged_data.agg({
            "red_call_flag": "sum",
            "enc1_flag": "sum",
            "enc2_flag": "sum",
            "enc3_flag": "sum"
        })

        grand_total_row = pd.DataFrame([grand_total])
        grand_total_row = grand_total_row.rename(columns={
            "red_call_flag": "Red Call",
            "enc1_flag": "Encroaching1",
            "enc2_flag": "Encroaching2",
            "enc3_flag": "Encroaching3"
        })

        grand_total_row["Platter1"] = grand_total_row["Red Call"] + grand_total_row["Encroaching1"]
        grand_total_row["Platter2"] = grand_total_row["Platter1"] + grand_total_row["Encroaching2"]
        grand_total_row["Platter3"] = grand_total_row["Platter2"] + grand_total_row["Encroaching3"]
        grand_total_row["Circle"] = "Grand Total"

        grand_total_row = grand_total_row[col_order]

        # FINAL STRUCTURE
        summary = pd.concat([
            summary,
            total_excl_row,
            tbr_row,
            grand_total_row
        ], ignore_index=True)

        # Write to Google Sheet
        try:
            worksheet = spreadsheet.worksheet("Daily Circlewise Platter")
        except gspread.WorksheetNotFound:
            worksheet = spreadsheet.add_worksheet("Daily Circlewise Platter", rows=5000, cols=30)

        worksheet.clear()
        data_to_write = [summary.columns.tolist()] + summary.astype(str).values.tolist()
        worksheet.update(data_to_write)

        # Call tracker with circlewise summary
        tracker(summary)

        show_popup("Circlewise platter report created successfully!", type="success")

    except Exception as e:
        print(f"Error in circlewise platter function: {e}")
        show_popup(f"Error in circlewise_platter is : {e}", type="error") 


def circlewise_platter_24():
    try:
        spreadsheet = connect_gsheet()

        alldata_ws = spreadsheet.worksheet("All_Data")
        merged_data = alldata_ws.get_all_values()
        
        merged_data = pd.DataFrame(merged_data[1:], columns=merged_data[0])

        # 1. Create a copy of data
        data = merged_data.copy()

        # # 2. Convert age_reg_days to numeric
        # data["age_reg_days"] = pd.to_numeric(
        #     data["age_reg_days"], errors="coerce"
        # )

        # # 3. Categorize calls
        # data["call_category24+"] = ""

        # data.loc[
        #     data["age_reg_days"] > 24, "call_category24+"
        # ] = "Black Call"

        # data.loc[
        #     data["age_reg_days"] == 24, "call_category24+"
        # ] = "Encroaching"

        # 4. Filter only Black Call and Encroaching
        filtered_data = data[
            data["call_category24+"].isin(["Black Call", "Encroaching"])
        ].copy()

        # 5. Circle-wise count
        circlewise_data = (
            filtered_data
            .groupby(["circle", "call_category24+"])
            .size()
            .unstack(fill_value=0)
            .reset_index()
        )

        # 6. Ensure both columns exist
        for col in ["Black Call", "Encroaching"]:
            if col not in circlewise_data.columns:
                circlewise_data[col] = 0

        # 7. Rename columns
        circlewise_data = circlewise_data.rename(columns={
            "Black Call": "black_call_count",
            "Encroaching": "encroaching_count"
        })

        # 8. Calculate total
        circlewise_data["Platter"] = (
            circlewise_data["black_call_count"] +
            circlewise_data["encroaching_count"]
        )

        # 9. Arrange and rename columns
        circlewise_data = circlewise_data[
            [
                "circle",
                "black_call_count",
                "encroaching_count",
                "Platter"
            ]
        ]

        circlewise_data = circlewise_data.rename(columns={
            "circle": "Circle",
            "black_call_count": "Black Calls",
            "encroaching_count": "Encroaching",
            "Platter": "Platter"
        })

        # 10. Add Total Row at the bottom
        total_row = pd.DataFrame([{
            "Circle": "Total",
            "Black Calls": circlewise_data["Black Calls"].sum(),
            "Encroaching": circlewise_data["Encroaching"].sum(),
            "Platter": circlewise_data["Platter"].sum()
        }])

        circlewise_data = pd.concat(
            [circlewise_data, total_row],
            ignore_index=True
        )
        sheet_name = "circlewise_24+platter"

        try:
            worksheet = spreadsheet.worksheet(sheet_name)
        except Exception:
            worksheet = spreadsheet.add_worksheet(
                title=sheet_name,
                rows=1000,
                cols=10
            )

        # Clear previous data
        worksheet.clear()

        # Convert DataFrame to Google Sheets compatible values
        upload_data = [
            circlewise_data.columns.tolist()
        ] + circlewise_data.fillna("").values.tolist()

        worksheet.update(
            values=upload_data,
            range_name="A1"
        )

        print("Circlewise 24+ Platter updated successfully.")

        return circlewise_data

    except Exception as e:
        print(f"Error in circlewise_platter_24 function: {e}")
        return None

def statuswise_platter_24():
    try:
        spreadsheet = connect_gsheet()
        
        alldata_ws  = spreadsheet.worksheet("All_Data")
        merged_data = alldata_ws.get_all_values()
                
        merged_data = pd.DataFrame(merged_data[1:], columns=merged_data[0])
        
        # 1. Create a copy of data
        data = merged_data.copy()
        
        # # 2. Convert age_reg_days to numeric
        # data["age_reg_days"] = pd.to_numeric(
        #     data["age_reg_days"], errors="coerce"
        # )
        
        # # 3. Categorize calls
        # data["call_category24+"] = ""
        
        # data.loc[
        #     data["age_reg_days"] > 24, "call_category24+"
        # ] = "Black Call"
        
        # data.loc[
        #     data["age_reg_days"] == 24, "call_category24+"
        # ] = "Encroaching"
        
        # 4. Filter only Black Call and Encroaching
        filtered_data = data[
            data["call_category24+"].isin(["Black Call", "Encroaching"])
        ].copy()
        
        # 5. Circle-wise count
        statuswise_data = (
            filtered_data
            .groupby(["status_code", "call_category24+"])
            .size()
            .unstack(fill_value=0)
            .reset_index()
        )
        
        # 6. Ensure both columns exist
        for col in ["Black Call", "Encroaching"]:
            if col not in statuswise_data.columns:
                statuswise_data[col] = 0
        
        # 7. Rename columns
        statuswise_data = statuswise_data.rename(columns={
            "Black Call": "black_call_count",
            "Encroaching": "encroaching_count"
        })
        
        # 8. Calculate total
        statuswise_data["Platter"] = (
            statuswise_data["black_call_count"] +
            statuswise_data["encroaching_count"]
        )
        
        # 9. Arrange and rename columns
        statuswise_data = statuswise_data[
            [
                "status_code",
                "black_call_count",
                "encroaching_count",
                "Platter"
            ]
        ]
        
        statuswise_data = statuswise_data.rename(columns={
            "status_code": "Status Code",
            "black_call_count": "Black Calls",
            "encroaching_count": "Encroaching",
            "Platter": "Platter"
        })
        
        # 10. Add Total Row at the bottom
        total_row = pd.DataFrame([{
            "Status Code": "Total",
            "Black Calls": statuswise_data["Black Calls"].sum(),
            "Encroaching": statuswise_data["Encroaching"].sum(),
            "Platter": statuswise_data["Platter"].sum()
        }])
        
        statuswise_data = pd.concat(
            [statuswise_data, total_row],
            ignore_index=True
        )
        sheet_name = "statuswise_24+platter"
        
        try:
            worksheet = spreadsheet.worksheet(sheet_name)
        except Exception:
            worksheet = spreadsheet.add_worksheet(
                title=sheet_name,
                rows=1000,
                cols=10
            )
        
        # Clear previous data
        worksheet.clear()
        
        # Convert DataFrame to Google Sheets compatible values
        upload_data = [
            statuswise_data.columns.tolist()
        ] + statuswise_data.fillna("").values.tolist()
        
        worksheet.update(
            values=upload_data,
            range_name="A1"
        )
        
        print("Statuswise 24+ Platter updated successfully.")
        return statuswise_data
    except Exception as e:
        print(f"Error in statuswise_platter_24 function: {e}")





def statuswise_redBlackCall_platter():
    try:
        spreadsheet = connect_gsheet()

        # 1. Fetch All_Data
        alldata_ws = spreadsheet.worksheet("All_Data")
        merged_data = alldata_ws.get_all_values()

        merged_data = pd.DataFrame(
            merged_data[1:],
            columns=merged_data[0]
        )

        data = merged_data.copy()

        # 2. Clean and normalize columns
        for col in [
            "category",
            "call_category24+",
            "status_code",
            "team",
            "service_id"
        ]:
            data[col] = data[col].astype(str).str.strip()

        # 3. Create Red Call and Black Call flags
        data["Red Call Count"] = (
            data["category"] == "Red Call"
        ).astype(int)

        data["Black Call Count"] = (
            data["call_category24+"] == "Black Call"
        ).astype(int)

        # ==========================================
        # TABLE 1: TEAMWISE + STATUSWISE SUMMARY
        # ==========================================

        # 4. Team-wise + Status-wise grouping
        statuswise_data = (
            data.groupby(
                ["team", "status_code"],
                dropna=False
            )[["Red Call Count", "Black Call Count"]]
            .sum()
            .reset_index()
        )

        # 5. Calculate Total
        statuswise_data["Total"] = (
            statuswise_data["Red Call Count"] +
            statuswise_data["Black Call Count"]
        )

        # 6. Rename columns
        statuswise_data = statuswise_data.rename(columns={
            "team": "Team",
            "status_code": "Status"
        })

        # 7. Add Grand Total
        total_row = pd.DataFrame([{
            "Team": "Grand Total",
            "Status": "",
            "Red Call Count": statuswise_data["Red Call Count"].sum(),
            "Black Call Count": statuswise_data["Black Call Count"].sum(),
            "Total": statuswise_data["Total"].sum()
        }])

        statuswise_redblack_data = pd.concat(
            [statuswise_data, total_row],
            ignore_index=True
        )

        # ==========================================
        # TABLE 2: TEAMWISE SUMMARY
        # ==========================================

        # 8. Filter Red Call or Black Call records
        team_filtered_data = data[
            (data["Red Call Count"] == 1) |
            (data["Black Call Count"] == 1)
        ].copy()

        # 9. Team-wise grouping
        teamwise_summary = (
            team_filtered_data
            .groupby("team", dropna=False)
            .agg(
                **{
                    "Red Call Count": ("Red Call Count", "sum"),
                    "Black Call Count": ("Black Call Count", "sum"),
                    "Unique Call Count": ("service_id", "nunique")
                }
            )
            .reset_index()
        )

        # 10. Calculate Total
        teamwise_summary["Total"] = (
            teamwise_summary["Red Call Count"] +
            teamwise_summary["Black Call Count"]
        )

        # 11. Arrange and rename columns
        teamwise_summary = teamwise_summary[
            [
                "team",
                "Red Call Count",
                "Black Call Count",
                "Total",
                "Unique Call Count"
            ]
        ].rename(columns={
            "team": "Team"
        })

        # 12. Add Grand Total
        team_total_row = pd.DataFrame([{
            "Team": "Grand Total",
            "Red Call Count": teamwise_summary["Red Call Count"].sum(),
            "Black Call Count": teamwise_summary["Black Call Count"].sum(),
            "Total": teamwise_summary["Total"].sum(),
            "Unique Call Count": team_filtered_data[
                "service_id"
            ].replace("", pd.NA).nunique()
        }])

        teamwise_summary = pd.concat(
            [teamwise_summary, team_total_row],
            ignore_index=True
        )

        # ==========================================
        # UPLOAD BOTH TABLES TO GOOGLE SHEET
        # ==========================================

        # 13. Create or access worksheet
        sheet_name = "Statuswise_RedBlackCall_Platter"

        try:
            worksheet = spreadsheet.worksheet(sheet_name)
        except Exception:
            worksheet = spreadsheet.add_worksheet(
                title=sheet_name,
                rows=1000,
                cols=10
            )

        # 14. Clear previous data
        worksheet.clear()

        # 15. Prepare first table
        upload_data = [
            ["TEAMWISE STATUSWISE RED & BLACK CALL SUMMARY"],
            statuswise_redblack_data.columns.tolist()
        ]

        upload_data += (
            statuswise_redblack_data.fillna("").values.tolist()
        )

        # 16. Add blank row and second table heading
        upload_data += [
            [],
            ["TEAMWISE RED, BLACK & UNIQUE CALL SUMMARY"],
            teamwise_summary.columns.tolist()
        ]

        # 17. Add second table data
        upload_data += (
            teamwise_summary.fillna("").values.tolist()
        )

        # 18. Upload to Google Sheet
        worksheet.update(
            values=upload_data,
            range_name="A1"
        )

        print(
            "Team-wise Status-wise and Team-wise Red/Black "
            "Call summaries updated successfully."
        )

        return statuswise_redblack_data, teamwise_summary

    except Exception as e:
        print(
            f"Error in statuswise_redBlackCall_platter function: {e}"
        )
        return None

def circlewise_redBlackCall_platter():
    try:
        spreadsheet = connect_gsheet()

        # 1. Fetch All_Data
        alldata_ws = spreadsheet.worksheet("All_Data")
        merged_data = alldata_ws.get_all_values()

        merged_data = pd.DataFrame(
            merged_data[1:],
            columns=merged_data[0]
        )

        data = merged_data.copy()

        # 2. Clean and normalize columns
        for col in [
            "category",
            "call_category24+",
            "circle",
            "team",
            "service_id"
        ]:
            data[col] = data[col].astype(str).str.strip()

        # 3. Create Red Call and Black Call flags
        data["Red Call Count"] = (
            data["category"] == "Red Call"
        ).astype(int)

        data["Black Call Count"] = (
            data["call_category24+"] == "Black Call"
        ).astype(int)

        # ==========================================
        # TABLE 1: TEAMWISE + STATUSWISE SUMMARY
        # ==========================================

        # 4. Team-wise + Status-wise grouping
        circlewise_data = (
            data.groupby(
                ["team", "circle"],
                dropna=False
            )[["Red Call Count", "Black Call Count"]]
            .sum()
            .reset_index()
        )

        # 5. Calculate Total
        circlewise_data["Total"] = (
            circlewise_data["Red Call Count"] +
            circlewise_data["Black Call Count"]
        )

        # 6. Rename columns
        circlewise_data = circlewise_data.rename(columns={
            "team": "Team",
            "circle": "Circle"
        })

        # 7. Add Grand Total
        total_row = pd.DataFrame([{
            "Team": "Grand Total",
            "Circle": "",
            "Red Call Count": circlewise_data["Red Call Count"].sum(),
            "Black Call Count": circlewise_data["Black Call Count"].sum(),
            "Total": circlewise_data["Total"].sum()
        }])

        circlewise_redblack_data = pd.concat(
            [circlewise_data, total_row],
            ignore_index=True
        )

        # ==========================================
        # TABLE 2: TEAMWISE SUMMARY
        # ==========================================

        # 8. Filter Red Call or Black Call records
        team_filtered_data = data[
            (data["Red Call Count"] == 1) |
            (data["Black Call Count"] == 1)
        ].copy()

        # 9. Team-wise grouping
        teamwise_summary = (
            team_filtered_data
            .groupby("team", dropna=False)
            .agg(
                **{
                    "Red Call Count": ("Red Call Count", "sum"),
                    "Black Call Count": ("Black Call Count", "sum"),
                    "Unique Call Count": ("service_id", "nunique")
                }
            )
            .reset_index()
        )

        # 10. Calculate Total
        teamwise_summary["Total"] = (
            teamwise_summary["Red Call Count"] +
            teamwise_summary["Black Call Count"]
        )

        # 11. Arrange and rename columns
        teamwise_summary = teamwise_summary[
            [
                "team",
                "Red Call Count",
                "Black Call Count",
                "Total",
                "Unique Call Count"
            ]
        ].rename(columns={
            "team": "Team"
        })

        # 12. Add Grand Total
        team_total_row = pd.DataFrame([{
            "Team": "Grand Total",
            "Red Call Count": teamwise_summary["Red Call Count"].sum(),
            "Black Call Count": teamwise_summary["Black Call Count"].sum(),
            "Total": teamwise_summary["Total"].sum(),
            "Unique Call Count": team_filtered_data[
                "service_id"
            ].replace("", pd.NA).nunique()
        }])

        teamwise_summary = pd.concat(
            [teamwise_summary, team_total_row],
            ignore_index=True
        )

        # ==========================================
        # UPLOAD BOTH TABLES TO GOOGLE SHEET
        # ==========================================

        # 13. Create or access worksheet
        sheet_name = "Circlewise_RedBlackCall_Platter"

        try:
            worksheet = spreadsheet.worksheet(sheet_name)
        except Exception:
            worksheet = spreadsheet.add_worksheet(
                title=sheet_name,
                rows=1000,
                cols=10
            )

        # 14. Clear previous data
        worksheet.clear()

        # 15. Prepare first table
        upload_data = [
            ["TEAMWISE CIRCLEWISE RED & BLACK CALL SUMMARY"],
            circlewise_redblack_data.columns.tolist()
        ]

        upload_data += (
            circlewise_redblack_data.fillna("").values.tolist()
        )

        # 16. Add blank row and second table heading
        upload_data += [
            [],
            ["TEAMWISE RED, BLACK & UNIQUE CALL SUMMARY"],
            teamwise_summary.columns.tolist()
        ]

        # 17. Add second table data
        upload_data += (
            teamwise_summary.fillna("").values.tolist()
        )

        # 18. Upload to Google Sheet
        worksheet.update(
            values=upload_data,
            range_name="A1"
        )

        print(
            "Team-wise Circle-wise and Team-wise Red/Black "
            "Call summaries updated successfully."
        )

        return circlewise_redblack_data, teamwise_summary

    except Exception as e:
        print(
            f"Error in circlewise_redBlackCall_platter function: {e}"
        )



def format_redBlackCall_excel_sheet(workbook, worksheet, df, title_text):
    try:
        # --------------------------------------------------
        # Colors
        # --------------------------------------------------

        yellow = "#F3E308"
        red = "#C00000"
        black = "#000000"
        dark_blue = "#1F4073"
        white = "#FFFFFF"

        team_colors = ["#E4DFEC", "#EEC3E8"]
        circle_color = "#FCE4D6"
        status_color = "#FCE4D6"
        total_color = "#BCEDAA"
        unique_color = "#DDEBF7"

        # --------------------------------------------------
        # Format properties
        # --------------------------------------------------

        base_border = 1
        thick_top_border = 2

        def create_format(properties, thick_top=False):
            props = properties.copy()
            props["border"] = base_border

            if thick_top:
                props["top"] = thick_top_border

            return workbook.add_format(props)

        formats = {
            "general": {
                "font_name": "Arial",
                "font_size": 10,
                "valign": "vcenter"
            },

            "title": {
                "bold": True,
                "font_name": "Arial",
                "font_size": 12,
                "font_color": black,
                "bg_color": yellow,
                "align": "center",
                "valign": "vcenter"
            },

            "header": {
                "bold": True,
                "font_name": "Arial",
                "font_color": black,
                "bg_color": yellow,
                "align": "center",
                "valign": "vcenter",
                "text_wrap": True
            },

            "red": {
                "bold": True,
                "font_name": "Arial",
                "font_color": white,
                "bg_color": red,
                "align": "center",
                "valign": "vcenter"
            },

            "black": {
                "bold": True,
                "font_name": "Arial",
                "font_color": white,
                "bg_color": black,
                "align": "center",
                "valign": "vcenter"
            },

            "team_1": {
                "font_name": "Arial",
                "font_size": 10,
                "bg_color": team_colors[0],
                "align": "center",
                "valign": "vcenter",
                "bold" : True 
            },

            "team_2": {
                "font_name": "Arial",
                "font_size": 10,
                "bg_color": team_colors[1],
                "align": "center",
                "valign": "vcenter",
                "bold" : True
            },

            "circle": {
                "font_name": "Arial",
                "font_size": 10,
                "bg_color": circle_color,
                "align": "center",
                "valign": "vcenter"
            },

            "status": {
                "font_name": "Arial",
                "font_size": 10,
                "bg_color": status_color,
                "align": "center",
                "valign": "vcenter"
            },

            "total_column": {
                "font_name": "Arial",
                "font_size": 10,
                "bg_color": total_color,
                "align": "center",
                "valign": "vcenter"
            },

            "unique": {
                "font_name": "Arial",
                "font_size": 10,
                "bg_color": unique_color,
                "align": "center",
                "valign": "vcenter"
            },

            "total_row": {
                "bold": True,
                "font_name": "Arial",
                "font_color": white,
                "bg_color": dark_blue,
                "align": "center",
                "valign": "vcenter"
            },

            "center": {
                "font_name": "Arial",
                "font_size": 10,
                "align": "center",
                "valign": "vcenter"
            }
        }

        # Create formats with and without thick top borders
        fmt = {}

        for name, properties in formats.items():
            fmt[name] = create_format(properties)
            fmt[name + "_top"] = create_format(
                properties,
                thick_top=True
            )

        # --------------------------------------------------
        # Identify tables dynamically
        # --------------------------------------------------

        table_positions = []

        for i, row in enumerate(df.values.tolist()):

            non_empty_values = [
                str(v).strip()
                for v in row
                if str(v).strip()
            ]

            # Title row: only one non-empty cell
            if len(non_empty_values) != 1:
                continue

            if i + 1 >= len(df):
                continue

            headers = df.iloc[i + 1].tolist()

            end_col = len(headers)

            while (
                end_col > 0
                and not str(headers[end_col - 1]).strip()
            ):
                end_col -= 1

            if end_col == 0:
                continue

            # Find table end
            table_end = i + 2

            while table_end < len(df):

                current_row = df.iloc[table_end].tolist()

                if not any(str(v).strip() for v in current_row):
                    break

                non_empty = [
                    str(v).strip()
                    for v in current_row
                    if str(v).strip()
                ]

                if len(non_empty) == 1:
                    break

                table_end += 1

            table_positions.append({
                "title_row": i,
                "header_row": i + 1,
                "data_start": i + 2,
                "table_end": table_end,
                "end_col": end_col
            })

        # --------------------------------------------------
        # Export tables
        # --------------------------------------------------

        output_row = 0

        for table in table_positions:

            title_row = table["title_row"]
            header_row = table["header_row"]
            data_start = table["data_start"]
            table_end = table["table_end"]
            end_col = table["end_col"]

            title_value = next(
                (
                    str(v).strip()
                    for v in df.iloc[title_row].tolist()
                    if str(v).strip()
                ),
                title_text
            )

            # Table title
            worksheet.merge_range(
                output_row,
                0,
                output_row,
                end_col - 1,
                title_value,
                fmt["title"]
            )

            # --------------------------------------------------
            # Identify important column indexes
            # --------------------------------------------------

            current_header = df.iloc[header_row].tolist()

            team_col = None
            circle_col = None
            status_col = None

            for col_num in range(end_col):

                header_text = str(
                    current_header[col_num]
                ).strip().lower()

                if team_col is None and "team" in header_text:
                    team_col = col_num

                if circle_col is None and "circle" in header_text:
                    circle_col = col_num

                if status_col is None and "status" in header_text:
                    status_col = col_num

            # --------------------------------------------------
            # Column headings - All Yellow
            # --------------------------------------------------

            for col_num in range(end_col):

                worksheet.write(
                    output_row + 1,
                    col_num,
                    current_header[col_num],
                    fmt["header"]
                )

            # --------------------------------------------------
            # Data rows
            # --------------------------------------------------

            previous_team = None
            team_group = -1

            for r in range(data_start, table_end):

                current_row = df.iloc[r].tolist()

                excel_row = output_row + 2 + (r - data_start)

                # Get current team
                current_team = ""

                if team_col is not None:
                    current_team = str(
                        current_row[team_col]
                    ).strip()

                # Detect team changes
                team_changed = False

                if current_team:

                    if previous_team is None:
                        team_group = 0

                    elif current_team.casefold() != previous_team.casefold():
                        team_group += 1
                        team_changed = True

                    previous_team = current_team

                # Total / Grand Total row
                first_value = (
                    str(current_row[0]).strip().lower()
                    if current_row else ""
                )

                is_total_row = first_value in [
                    "total",
                    "grand total"
                ]

                for col_num in range(end_col):

                    value = current_row[col_num]

                    if pd.isna(value):
                        value = ""

                    header_text = str(
                        current_header[col_num]
                    ).strip().lower()

                    # Total row takes priority
                    if is_total_row:
                        selected_format = "total_row"

                    # Red Call column
                    elif "red call" in header_text:
                        selected_format = "red"

                    # Black Call column
                    elif "black call" in header_text:
                        selected_format = "black"

                    # Unique Call Count
                    elif "unique call count" in header_text:
                        selected_format = "unique"

                    # Total column
                    elif "total" in header_text:
                        selected_format = "total_column"

                    # Team column
                    elif col_num == team_col:
                        selected_format = (
                            "team_1"
                            if team_group % 2 == 0
                            else "team_2"
                        )

                    # Circle column
                    elif col_num == circle_col:
                        selected_format = "circle"

                    # Status column
                    elif col_num == status_col:
                        selected_format = "status"

                    # First column
                    elif col_num == 0:
                        selected_format = "general"

                    else:
                        selected_format = "center"

                    # Add thick top border when team changes
                    if team_changed:
                        selected_format += "_top"

                    worksheet.write(
                        excel_row,
                        col_num,
                        value,
                        fmt[selected_format]
                    )

            # --------------------------------------------------
            # Dynamic column widths
            # --------------------------------------------------

            for col_num in range(end_col):

                col_values = [
                    str(df.iloc[r, col_num])
                    if pd.notna(df.iloc[r, col_num])
                    else ""
                    for r in range(title_row, table_end)
                ]

                max_length = max(
                    [len(v) for v in col_values] + [10]
                )

                width = min(
                    max(max_length + 3, 12),
                    35
                )

                worksheet.set_column(
                    col_num,
                    col_num,
                    width,
                    fmt["general"]
                )

            # Two blank rows between tables
            output_row += (
                2 + (table_end - data_start) + 2
            )

        print(f"Excel formatting applied: {title_text}")

    except Exception as e:
        print(
            f"Error formatting Excel sheet {title_text}: {e}"
        )


# def tracker(df):
#     try:
#         spreadsheet = connect_gsheet()
#         # Set timezone to India
#         IST = pytz.timezone('Asia/Kolkata')
#         today_str = datetime.now().strftime("%Y-%m-%d")
#         time_str  = datetime.now(IST).strftime("%H:%M")

#         # --- Get or create Tracker worksheet ---
#         try:
#             worksheet = spreadsheet.worksheet("Tracker")
#         except gspread.WorksheetNotFound:
#             worksheet = spreadsheet.add_worksheet("Tracker", rows=1000, cols=50)

#         # --- Read existing data (returns list of lists) ---
#         existing_data = worksheet.get_all_values()

#         # --- Check if first DATA row has today's date ---
#         if not existing_data or len(existing_data) < 2 or existing_data[1][0] != today_str:
#             worksheet.clear()
#             existing_data = []

#         # ================== ✅ NEW LOGIC (FILTER TILL TOTAL EXCL TBR) ==================

#         df["Circle"] = df["Circle"].astype(str)

#         mask_total_excl = df["Circle"].str.strip().str.upper() == "TOTAL (EXCL TBR)"

#         if mask_total_excl.any():
#             cutoff_index = df[mask_total_excl].index[0]
#             df = df.loc[:cutoff_index].copy()

#         # Rename to "Total"
#         df["Circle"] = df["Circle"].replace({
#             "Total (Excl TBR)": "Total",
#             "TOTAL (EXCL TBR)": "Total"
#         })

#         # ============================================================================

#         # --- Extract Circle + Platter1 + Platter2 ---
#         platter_data = df[["Circle", "Platter1", "Platter2"]].copy()
#         platter_data["Circle"] = platter_data["Circle"].astype(str)
#         platter_data["Platter1"] = pd.to_numeric(platter_data["Platter1"], errors='coerce').fillna(0)
#         platter_data["Platter2"] = pd.to_numeric(platter_data["Platter2"], errors='coerce').fillna(0)

#         new_p1_col = f"{time_str} P1"
#         new_p2_col = f"{time_str} P2"

#         # Helper: push Total row(s) to the very bottom
#         def sort_total_to_bottom(df_in):
#             is_total = df_in["Circle"].str.strip().str.lower() == "total"
#             return pd.concat(
#                 [df_in[~is_total], df_in[is_total]],
#                 ignore_index=True
#             )

#         if not existing_data:
#             # --- First run ---
#             header = ["Date", "Circle", new_p1_col, new_p2_col]
#             rows = [header]

#             for _, row in platter_data.iterrows():
#                 rows.append([
#                     today_str,
#                     str(row["Circle"]),
#                     str(row["Platter1"]),
#                     str(row["Platter2"])
#                 ])

#             worksheet.update(rows)

#         else:
#             # --- Subsequent runs ---
#             existing_df = pd.DataFrame(existing_data[1:], columns=existing_data[0])
#             existing_df["Circle"] = existing_df["Circle"].astype(str)

#             # Build lookup dict
#             platter_dict = {
#                 str(row["Circle"]): (str(row["Platter1"]), str(row["Platter2"]))
#                 for _, row in platter_data.iterrows()
#             }

#             # Add new circles if any
#             existing_circles = set(existing_df["Circle"].tolist())
#             new_circles = [c for c in platter_dict if c not in existing_circles]

#             if new_circles:
#                 empty_row = {col: "0" for col in existing_df.columns}
#                 new_rows = []

#                 for circle in new_circles:
#                     row = empty_row.copy()
#                     row["Date"] = today_str
#                     row["Circle"] = circle
#                     new_rows.append(row)

#                 new_rows_df = pd.DataFrame(new_rows)
#                 existing_df = pd.concat([existing_df, new_rows_df], ignore_index=True)

#             # Add new time columns
#             existing_df[new_p1_col] = existing_df["Circle"].map(
#                 lambda c: platter_dict.get(c, ("0", "0"))[0]
#             )
#             existing_df[new_p2_col] = existing_df["Circle"].map(
#                 lambda c: platter_dict.get(c, ("0", "0"))[1]
#             )

#             # Move Total to bottom
#             existing_df = sort_total_to_bottom(existing_df)

#             # Convert to list
#             updated_rows = [existing_df.columns.tolist()] + existing_df.values.tolist()

#             # Sort based on latest P1
#             headers = updated_rows[0]
#             p1_indices = [i for i, h in enumerate(headers) if h.endswith("P1")]
#             latest_p1_idx = p1_indices[-1]

#             middle_rows = sorted(
#                 updated_rows[1:len(updated_rows)-1],
#                 key=lambda x: int(float(x[latest_p1_idx])) if x[latest_p1_idx] not in ("", None) else 0,
#                 reverse=True
#             )

#             new_rows = [headers] + middle_rows + [updated_rows[-1]]

#             worksheet.clear()
#             worksheet.update(new_rows)

#         show_popup("Tracker updated successfully!", type="success")

#     except Exception as e:
#         print(f"Error in tracker function is: {e}")
#         show_popup(f"Error in tracker function is: {e}", type="error")

# def tracker(df):
#     try:
#         spreadsheet = connect_gsheet()
#         # Set timezone to India
#         IST = pytz.timezone('Asia/Kolkata')
#         today_str = datetime.now().strftime("%Y-%m-%d")
#         time_str  = datetime.now(IST).strftime("%H:%M")

#         # --- Get or create Tracker worksheet ---
#         try:
#             worksheet = spreadsheet.worksheet("Tracker")
#         except gspread.WorksheetNotFound:
#             worksheet = spreadsheet.add_worksheet("Tracker", rows=1000, cols=50)

#         # --- Read existing data (returns list of lists) ---
#         existing_data = worksheet.get_all_values()

#         # --- Check if first DATA row has today's date ---
#         if not existing_data or len(existing_data) < 2 or existing_data[1][0] != today_str:
#             worksheet.clear()
#             existing_data = []

#         # ================== ✅ NEW LOGIC (FILTER TILL TOTAL EXCL TBR) ==================

#         df["Circle"] = df["Circle"].astype(str)

#         mask_total_excl = df["Circle"].str.strip().str.upper() == "TOTAL (EXCL TBR)"

#         if mask_total_excl.any():
#             cutoff_index = df[mask_total_excl].index[0]
#             df = df.loc[:cutoff_index].copy()

#         # Rename to "Total"
#         df["Circle"] = df["Circle"].replace({
#             "Total (Excl TBR)": "Total",
#             "TOTAL (EXCL TBR)": "Total"
#         })

#         # ============================================================================

#         # --- Extract Circle + Platter1 + Platter2 ---
#         platter_data = df[["Circle", "Platter1", "Platter2", "Platter2"]].copy()
#         platter_data["Circle"] = platter_data["Circle"].astype(str)
#         platter_data["Platter1"] = pd.to_numeric(platter_data["Platter1"], errors='coerce').fillna(0)
#         platter_data["Platter2"] = pd.to_numeric(platter_data["Platter2"], errors='coerce').fillna(0)
#         platter_data["Platter3"] = pd.to_numeric(platter_data["Platter3"], errors='coerce').fillna(0)

#         new_p1_col = f"{time_str} P1"
#         new_p2_col = f"{time_str} P2"
#         new_p3_col = f"{time_str} P3"

#         # Helper: push Total row(s) to the very bottom
#         def sort_total_to_bottom(df_in):
#             is_total = df_in["Circle"].str.strip().str.lower() == "total"
#             return pd.concat(
#                 [df_in[~is_total], df_in[is_total]],
#                 ignore_index=True
#             )

#         if not existing_data:
#             # --- First run ---
#             header = ["Date", "Circle", new_p1_col, new_p2_col, new_p3_col]
#             rows = [header]

#             for _, row in platter_data.iterrows():
#                 rows.append([
#                     today_str,
#                     str(row["Circle"]),
#                     str(row["Platter1"]),
#                     str(row["Platter2"]),
#                     str(row["Platter3"])
#                 ])

#             worksheet.update(rows)

#         else:
#             # --- Subsequent runs ---
#             existing_df = pd.DataFrame(existing_data[1:], columns=existing_data[0])
#             existing_df["Circle"] = existing_df["Circle"].astype(str)

#             # Build lookup dict
#             platter_dict = {
#                 str(row["Circle"]): (str(row["Platter1"]), str(row["Platter2"]), str(row["Platter3"]))
#                 for _, row in platter_data.iterrows()
#             }

#             # Add new circles if any
#             existing_circles = set(existing_df["Circle"].tolist())
#             new_circles = [c for c in platter_dict if c not in existing_circles]

#             if new_circles:
#                 empty_row = {col: "0" for col in existing_df.columns}
#                 new_rows = []

#                 for circle in new_circles:
#                     row = empty_row.copy()
#                     row["Date"] = today_str
#                     row["Circle"] = circle
#                     new_rows.append(row)

#                 new_rows_df = pd.DataFrame(new_rows)
#                 existing_df = pd.concat([existing_df, new_rows_df], ignore_index=True)

#             # Add new time columns
#             existing_df[new_p1_col] = existing_df["Circle"].map(
#                 lambda c: platter_dict.get(c, ("0", "0", "0"))[0]
#             )
#             existing_df[new_p2_col] = existing_df["Circle"].map(
#                 lambda c: platter_dict.get(c, ("0", "0", "0"))[1]
#             )
#             existing_df[new_p3_col] = existing_df["Circle"].map(
#                 lambda c: platter_dict.get(c, ("0", "0", "0"))[1]
#             )
#             # Move Total to bottom
#             existing_df = sort_total_to_bottom(existing_df)

#             # Convert to list
#             updated_rows = [existing_df.columns.tolist()] + existing_df.values.tolist()

#             # Sort based on latest P1
#             headers = updated_rows[0]
#             p1_indices = [i for i, h in enumerate(headers) if h.endswith("P1")]
#             latest_p1_idx = p1_indices[-1]

#             middle_rows = sorted(
#                 updated_rows[1:len(updated_rows)-1],
#                 key=lambda x: int(float(x[latest_p1_idx])) if x[latest_p1_idx] not in ("", None) else 0,
#                 reverse=True
#             )

#             new_rows = [headers] + middle_rows + [updated_rows[-1]]

#             worksheet.clear()
#             worksheet.update(new_rows)

#         show_popup("Tracker updated successfully!", type="success")

#     except Exception as e:
#         print(f"Error in tracker function is: {e}")
#         show_popup(f"Error in tracker function is: {e}", type="error")

        
def tracker(df):
    try:
        spreadsheet = connect_gsheet()
        # Set timezone to India
        IST = pytz.timezone('Asia/Kolkata')
        today_str = datetime.now().strftime("%Y-%m-%d")
        time_str  = datetime.now(IST).strftime("%H:%M")

        # --- Get or create Tracker worksheet ---
        try:
            worksheet = spreadsheet.worksheet("Tracker")
        except gspread.WorksheetNotFound:
            worksheet = spreadsheet.add_worksheet("Tracker", rows=1000, cols=50)

        # --- Read existing data (returns list of lists) ---
        existing_data = worksheet.get_all_values()

        # --- Check if first DATA row has today's date ---
        if not existing_data or len(existing_data) < 2 or existing_data[1][0] != today_str:
            worksheet.clear()
            existing_data = []

        # ================== FILTER TILL TOTAL EXCL TBR ==================

        df["Circle"] = df["Circle"].astype(str)

        mask_total_excl = df["Circle"].str.strip().str.upper() == "TOTAL (EXCL TBR)"

        if mask_total_excl.any():
            cutoff_index = df[mask_total_excl].index[0]
            df = df.loc[:cutoff_index].copy()

        # Rename to "Total"
        df["Circle"] = df["Circle"].replace({
            "Total (Excl TBR)": "Total",
            "TOTAL (EXCL TBR)": "Total"
        })

        # =================================================================

        # --- Extract Circle + Platter1 + Platter2 + Platter3 ---
        platter_data = df[["Circle", "Platter1", "Platter2", "Platter3"]].copy()
        platter_data["Circle"]   = platter_data["Circle"].astype(str)
        platter_data["Platter1"] = pd.to_numeric(platter_data["Platter1"], errors='coerce').fillna(0)
        platter_data["Platter2"] = pd.to_numeric(platter_data["Platter2"], errors='coerce').fillna(0)
        platter_data["Platter3"] = pd.to_numeric(platter_data["Platter3"], errors='coerce').fillna(0)

        new_p1_col = f"{time_str} P1"
        new_p2_col = f"{time_str} P2"
        new_p3_col = f"{time_str} P3"

        # Helper: push Total row(s) to the very bottom
        def sort_total_to_bottom(df_in):
            is_total = df_in["Circle"].str.strip().str.lower() == "total"
            return pd.concat(
                [df_in[~is_total], df_in[is_total]],
                ignore_index=True
            )

        if not existing_data:
            # --- First run ---
            header = ["Date", "Circle", new_p1_col, new_p2_col, new_p3_col]
            rows = [header]

            for _, row in platter_data.iterrows():
                rows.append([
                    today_str,
                    str(row["Circle"]),
                    str(row["Platter1"]),
                    str(row["Platter2"]),
                    str(row["Platter3"])
                ])

            worksheet.update(rows)

        else:
            # --- Subsequent runs ---
            existing_df = pd.DataFrame(existing_data[1:], columns=existing_data[0])
            existing_df["Circle"] = existing_df["Circle"].astype(str)

            # ✅ Fix: Backfill missing P3 columns for old timestamps (P1/P2 only structure)
            existing_p2_cols = [col for col in existing_df.columns if col.endswith("P2")]
            for p2_col in existing_p2_cols:
                timestamp = p2_col.replace(" P2", "")
                p3_col = f"{timestamp} P3"
                if p3_col not in existing_df.columns:
                    p2_idx = existing_df.columns.tolist().index(p2_col)
                    existing_df.insert(p2_idx + 1, p3_col, "0")

            # Build lookup dict
            platter_dict = {
                str(row["Circle"]): (str(row["Platter1"]), str(row["Platter2"]), str(row["Platter3"]))
                for _, row in platter_data.iterrows()
            }

            # Add new circles if any
            existing_circles = set(existing_df["Circle"].tolist())
            new_circles = [c for c in platter_dict if c not in existing_circles]

            if new_circles:
                empty_row = {col: "0" for col in existing_df.columns}
                new_rows = []

                for circle in new_circles:
                    row = empty_row.copy()
                    row["Date"] = today_str
                    row["Circle"] = circle
                    new_rows.append(row)

                new_rows_df = pd.DataFrame(new_rows)
                existing_df = pd.concat([existing_df, new_rows_df], ignore_index=True)

            # Add new time columns
            existing_df[new_p1_col] = existing_df["Circle"].map(
                lambda c: platter_dict.get(c, ("0", "0", "0"))[0]
            )
            existing_df[new_p2_col] = existing_df["Circle"].map(
                lambda c: platter_dict.get(c, ("0", "0", "0"))[1]
            )
            existing_df[new_p3_col] = existing_df["Circle"].map(
                lambda c: platter_dict.get(c, ("0", "0", "0"))[2]
            )

            # Move Total to bottom
            existing_df = sort_total_to_bottom(existing_df)

            # Convert to list
            updated_rows = [existing_df.columns.tolist()] + existing_df.values.tolist()

            # Sort middle rows based on latest P1 (excluding header and last Total row)
            headers = updated_rows[0]
            p1_indices = [i for i, h in enumerate(headers) if h.endswith("P1")]
            latest_p1_idx = p1_indices[-1]

            middle_rows = sorted(
                updated_rows[1:len(updated_rows)-1],
                key=lambda x: int(float(x[latest_p1_idx])) if x[latest_p1_idx] not in ("", None) else 0,
                reverse=True
            )

            new_rows = [headers] + middle_rows + [updated_rows[-1]]

            worksheet.clear()
            worksheet.update(new_rows)

        show_popup("Tracker updated successfully!", type="success")

    except Exception as e:
        print(f"Error in tracker function is: {e}")
        show_popup(f"Error in tracker function is: {e}", type="error")
                
def statuswise_platter(merged_data):
    try:
        spreadsheet = connect_gsheet()

        summary = merged_data.groupby("status_code").agg({
            "red_call_flag": "sum", "enc1_flag": "sum", "enc2_flag": "sum", "enc3_flag": "sum"
        }).reset_index()

        summary = summary.rename(columns={
            "status_code": "Status", "red_call_flag": "Red Call",
            "enc1_flag": "Encroaching1", "enc2_flag": "Encroaching2", "enc3_flag": "Encroaching3"
        })

        summary["Platter1"] = summary["Red Call"] + summary["Encroaching1"]
        summary["Platter2"] = summary["Platter1"] + summary["Encroaching2"]
        summary["Platter3"] = summary["Platter2"] + summary["Encroaching3"]
        
        col_order = ["Status", "Red Call", "Encroaching1", "Platter1","Encroaching2", "Platter2","Encroaching3", "Platter3"]
        summary = summary[col_order]

    

        # Sort before totals
        summary = summary.sort_values("Platter1", ascending=False).reset_index(drop=True)

        # Separate "To Be Rejected"
        rejected_df = summary[summary["Status"] == "TO_BE_REJECTED"]
        remaining_df = summary[summary["Status"] != "TO_BE_REJECTED"]

        # Ensure ONLY ONE rejected row (aggregate if needed)
        if not rejected_df.empty:
            rejected_sum = rejected_df.select_dtypes(include='number').sum()
            rejected_row = pd.DataFrame([rejected_sum])
            rejected_row["Status"] = "To Be Rejected"
        else:
            rejected_row = pd.DataFrame(columns=summary.columns)

        # Total WITHOUT "To Be Rejected"
        total_excl = remaining_df.select_dtypes(include='number').sum()
        total_excl_row = pd.DataFrame([total_excl])
        total_excl_row["Status"] = "Total (Excl TBR)"

        # Grand Total INCLUDING everything
        grand_total = summary.select_dtypes(include='number').sum()
        grand_total_row = pd.DataFrame([grand_total])
        grand_total_row["Status"] = "Grand Total (Incl TBR)"

        # FINAL ORDER (this is the key part)
        final_df = pd.concat([
            remaining_df,
            total_excl_row,
            rejected_row,
            grand_total_row
        ], ignore_index=True)

        summary = final_df

        # To write data in google sheet
        if summary is not None and not summary.empty:
            try:
                worksheet = spreadsheet.worksheet("Statuswise Platter")
            except gspread.WorksheetNotFound:
                worksheet = spreadsheet.add_worksheet("Statuswise Platter", rows=5000, cols=30)
            
            # Clear existing data and write fresh
            worksheet.clear()
            
            # Convert DataFrame to list of lists
            data_to_write = [summary.columns.tolist()] + summary.astype(str).values.tolist()
            worksheet.update(data_to_write)
        
        show_popup("Statuswise platter report created successfully!", type = "success")        
    except Exception as e:
        print(f"Error in statuswise_platter function : {e}")
        show_popup(f"Error in statuswise_platter is : {e}", type = "error")


def rancdwc_status_platter(merged_data):
    try:
        spreadsheet = connect_gsheet()

        # To write data in google sheet
        try:
            worksheet = spreadsheet.worksheet("RAN_C_DWC")
        except gspread.WorksheetNotFound:
            worksheet = spreadsheet.add_worksheet("RAN_C_DWC", rows=5000, cols=30)
            
        # Clear existing data and write fresh
        worksheet.clear()

        summary = merged_data[merged_data["status_code"].str.upper().str.strip() == "RAN_C_DWC"]
        
        if not merged_data.empty:
            summary = summary.groupby("circle").agg({
                "red_call_flag": "sum", "enc1_flag": "sum", "enc2_flag": "sum", "enc3_flag": "sum"
            }).reset_index()

            summary = summary.rename(columns={
                "circle": "Circle", "red_call_flag": "Red Call",
                "enc1_flag": "Encroaching1", "enc2_flag": "Encroaching2", "enc3_flag": "Encroaching3"
            })

            summary["Platter1"] = summary["Red Call"] + summary["Encroaching1"]
            summary["Platter2"] = summary["Platter1"] + summary["Encroaching2"]
            summary["Platter3"] = summary["Platter2"] + summary["Encroaching3"]
            
            col_order = ["Circle", "Red Call", "Encroaching1", "Platter1","Encroaching2", "Platter2","Encroaching3", "Platter3"]
            summary = summary[col_order]
            
            # Droping the rows where Platter2 is zero
            # summary= summary[summary["Platter2"] != 0]

            # Sort by Platter1 descending BEFORE adding Total row
            summary = summary.sort_values("Platter1", ascending=False).reset_index(drop=True)

            totals = summary.select_dtypes(include='number').sum()
            total_row = pd.DataFrame([totals])
            total_row["Circle"] = "Total"
            summary = pd.concat([summary, total_row], ignore_index=True)
            
            # Convert DataFrame to list of lists
            data_to_write = [summary.columns.tolist()] + summary.astype(str).values.tolist()
            worksheet.update(data_to_write)

            show_popup("ranc_dwc platter report created successfully!", type = "success")
    except Exception as e:
        print(f"Error in ranc_dwc status platter function: {e}")
        show_popup(f"Error in ranc_dwc status platter function : {e}", type = "error")

def pdna_status_platter(merged_data):
    try:
        spreadsheet = connect_gsheet()

        # To write data in google sheet
        # Open or create the worksheet
        try:
            worksheet = spreadsheet.worksheet("PDNA")
        except gspread.WorksheetNotFound:
            worksheet = spreadsheet.add_worksheet("PDNA", rows=5000, cols=30)
            
        # Clear existing data and write fresh
        worksheet.clear()

        merged_data = merged_data[merged_data["status_code"].str.upper().str.strip() == "PART_DECLARED_NOT_AVAILABLE"]
        
        if not merged_data.empty:
            summary = merged_data.groupby("circle").agg({
                "red_call_flag": "sum", "enc1_flag": "sum", "enc2_flag": "sum", "enc3_flag": "sum"
            }).reset_index()

            summary = summary.rename(columns={
                "circle": "Circle", "red_call_flag": "Red Call",
                "enc1_flag": "Encroaching1", "enc2_flag": "Encroaching2", "enc3_flag": "Encroaching3"
            })

            summary["Platter1"] = summary["Red Call"] + summary["Encroaching1"]
            summary["Platter2"] = summary["Platter1"] + summary["Encroaching2"]
            summary["Platter3"] = summary["Platter2"] + summary["Encroaching3"]
            
            col_order = ["Circle", "Red Call", "Encroaching1", "Platter1","Encroaching2", "Platter2","Encroaching3", "Platter3"]
            summary = summary[col_order]

            # Droping the rows where Platter2 is zero
            # summary= summary[summary["Platter2"] != 0]

            # Sort by Platter1 descending BEFORE adding Total row
            summary = summary.sort_values("Platter1", ascending=False).reset_index(drop=True)
            
            totals = summary.select_dtypes(include='number').sum()
            total_row = pd.DataFrame([totals])
            total_row["Circle"] = "Total"
            summary = pd.concat([summary, total_row], ignore_index=True)
            
            # Convert DataFrame to list of lists
            data_to_write = [summary.columns.tolist()] + summary.astype(str).values.tolist()
            worksheet.update(data_to_write)
            
            show_popup("PDNA platter report created successfully!", type = "success")
    except Exception as e:
        print(f"Error in pdna_status_platter function is : {e}")
        show_popup(f"Error in pdna_status_platter function : {e}", type = "error")
    
def work_allocated_status_platter(merged_data):
    try:
        spreadsheet = connect_gsheet()

        # To write data in google sheet
        # Open or create the worksheet
        try:
            worksheet = spreadsheet.worksheet("WORK_ALLOCATED")
        except gspread.WorksheetNotFound:
            worksheet = spreadsheet.add_worksheet("WORK_ALLOCATED", rows=5000, cols=30)

        # Clear existing data and write fresh
        worksheet.clear()
        
        merged_data = merged_data[(merged_data["status_code"].str.upper().str.strip() == "WORK_ALLOCATED")]
        
        # merged_data = merged_data[(merged_data["status_code"].str.upper().str.strip() == "RAN_C_CN_DUE") | (merged_data["status_code"].str.upper().str.strip() == "WORK_IN_PROGRESS")]
        
        if not merged_data.empty:
            summary = merged_data.groupby("circle").agg({
                "red_call_flag": "sum", "enc1_flag": "sum", "enc2_flag": "sum", "enc3_flag": "sum"
            }).reset_index()

            summary = summary.rename(columns={
                "circle": "Circle", "red_call_flag": "Red Call",
                "enc1_flag": "Encroaching1", "enc2_flag": "Encroaching2", "enc3_flag": "Encroaching3"
            })

            summary["Platter1"] = summary["Red Call"] + summary["Encroaching1"]
            summary["Platter2"] = summary["Platter1"] + summary["Encroaching2"]
            summary["Platter3"] = summary["Platter2"] + summary["Encroaching3"]
            
            col_order = ["Circle", "Red Call", "Encroaching1", "Platter1","Encroaching2", "Platter2","Encroaching3", "Platter3"]
            summary = summary[col_order]

            # Droping the rows where Platter2 is zero
            # summary= summary[summary["Platter2"] != 0]

            # Sort by Platter1 descending BEFORE adding Total row
            summary = summary.sort_values("Platter1", ascending=False).reset_index(drop=True)
            
            totals = summary.select_dtypes(include='number').sum()
            total_row = pd.DataFrame([totals])
            total_row["Circle"] = "Total"
            summary = pd.concat([summary, total_row], ignore_index=True)
            
            # Convert DataFrame to list of lists
            data_to_write = [summary.columns.tolist()] + summary.astype(str).values.tolist()
            worksheet.update(data_to_write)
            
            show_popup("WORK_ALLOCATED report created successfully!", type = "success")
    except Exception as e:
        print(f"Error in work_allocated_status_platter function : {e}")
        show_popup(f"Error in WORK_ALLOCATED report function : {e}", type = "error")

def ran_cn_due_status_platter(merged_data):
    try:
        spreadsheet = connect_gsheet()

        # To write data in google sheet
        # Open or create the worksheet
        try:
            worksheet = spreadsheet.worksheet("RAN_CN_DUE")
        except gspread.WorksheetNotFound:
            worksheet = spreadsheet.add_worksheet("RAN_CN_DUE", rows=5000, cols=30)

        # Clear existing data and write fresh
        worksheet.clear()
        
        merged_data = merged_data[(merged_data["status_code"].str.upper().str.strip() == "RAN_C_CN_DUE") | (merged_data["status_code"].str.upper().str.strip() == "RAN_D_CN_DUE")]
        
        if not merged_data.empty:
            summary = merged_data.groupby("circle").agg({
                "red_call_flag": "sum", "enc1_flag": "sum", "enc2_flag": "sum", "enc3_flag": "sum"
            }).reset_index()

            summary = summary.rename(columns={
                "circle": "Circle", "red_call_flag": "Red Call",
                "enc1_flag": "Encroaching1", "enc2_flag": "Encroaching2", "enc3_flag": "Encroaching3"
            })

            summary["Platter1"] = summary["Red Call"] + summary["Encroaching1"]
            summary["Platter2"] = summary["Platter1"] + summary["Encroaching2"]
            summary["Platter3"] = summary["Platter2"] + summary["Encroaching3"]
            
            col_order = ["Circle", "Red Call", "Encroaching1", "Platter1","Encroaching2", "Platter2","Encroaching3", "Platter3"]
            summary = summary[col_order]

            # Droping the rows where Platter2 is zero
            summary= summary[summary["Platter2"] != 0]

            # Sort by Platter1 descending BEFORE adding Total row
            summary = summary.sort_values("Platter1", ascending=False).reset_index(drop=True)
            
            totals = summary.select_dtypes(include='number').sum()
            total_row = pd.DataFrame([totals])
            total_row["Circle"] = "Total"
            summary = pd.concat([summary, total_row], ignore_index=True)

            
            # Convert DataFrame to list of lists
            data_to_write = [summary.columns.tolist()] + summary.astype(str).values.tolist()
            worksheet.update(data_to_write)
            
            show_popup("RAN_CN_DUE report created successfully!", type = "success")
    except Exception as e:
        print(f"Error in ran_cn_due_status_platter function : {e}")
        show_popup(f"Error in RAN_CN_DUE report function : {e}", type = "error")


def dealerwise_platter(merged_data):
    try:
        spreadsheet = connect_gsheet()

        # To write data in google sheet
        # Open or create the worksheet
        try:
            worksheet = spreadsheet.worksheet("Dealer Platter")
        except gspread.WorksheetNotFound:
            worksheet = spreadsheet.add_worksheet("Dealer Platter", rows=5000, cols=30)

        # Clear existing data and write fresh
        worksheet.clear()

        filtered_data = merged_data[
        (merged_data["status_code"].str.upper().str.strip().isin(["RAN_C_CN_DUE", "RAN_D_CN_DUE"])) |
        (~merged_data["status_code"].str.upper().str.strip().isin(["RAN_C_CN_DUE", "RAN_D_CN_DUE"]) & 
        (merged_data["customer_type"].str.lower().str.strip() == "dealer"))
        ]

        if not filtered_data.empty:
            summary = filtered_data.groupby("circle").agg({
                "red_call_flag": "sum", "enc1_flag": "sum", "enc2_flag": "sum", "enc3_flag": "sum"
            }).reset_index()

            summary = summary.rename(columns={
                "circle": "Circle", "red_call_flag": "Red Call",
                "enc1_flag": "Encroaching1", "enc2_flag": "Encroaching2", "enc3_flag": "Encroaching3"
            })

            summary["Platter1"] = summary["Red Call"] + summary["Encroaching1"]
            summary["Platter2"] = summary["Platter1"] + summary["Encroaching2"]
            summary["Platter3"] = summary["Platter2"] + summary["Encroaching3"]
            
            col_order = ["Circle", "Red Call", "Encroaching1", "Platter1","Encroaching2", "Platter2","Encroaching3", "Platter3"]
            summary = summary[col_order]
            
            # Droping the rows where Platter2 is zero
            summary= summary[summary["Platter2"] != 0]

            # Sort by Platter1 descending BEFORE adding Total row
            summary = summary.sort_values("Platter1", ascending=False).reset_index(drop=True)


            totals = summary.select_dtypes(include='number').sum()
            total_row = pd.DataFrame([totals])
            total_row["Circle"] = "Total"
            summary = pd.concat([summary, total_row], ignore_index=True)
            
            # Convert DataFrame to list of lists
            data_to_write = [summary.columns.tolist()] + summary.astype(str).values.tolist()
            worksheet.update(data_to_write)

            show_popup("dealerwise_platter report created successfully!", type = "success")
    except Exception as e:
        print(f"Error in dealerwise_platter function : {e}")
        show_popup(f"Error in dealerwise_platter report function : {e}", type = "error")



def companynamewise_platter(merged_data):
    try:
        spreadsheet = connect_gsheet()

        # 1. Separate non-TBR and TBR records
        merged_data1 = merged_data[
            merged_data["status_code"] != "TO_BE_REJECTED"
        ].copy()

        tbr_data = merged_data[
            merged_data["status_code"] == "TO_BE_REJECTED"
        ].copy()

        # 2. Group non-TBR records by company and circle
        summary = (
            merged_data1.groupby(
                ["company_name", "circle"],
                dropna=False
            )
            .agg({
                "red_call_flag": "sum",
                "enc1_flag": "sum",
                "enc2_flag": "sum",
                "enc3_flag": "sum"
            })
            .reset_index()
        )

        # 3. Rename columns
        summary = summary.rename(columns={
            "company_name": "ASP",
            "circle": "Circle",
            "red_call_flag": "Red Call",
            "enc1_flag": "Encroaching1",
            "enc2_flag": "Encroaching2",
            "enc3_flag": "Encroaching3"
        })

        # 4. Calculate platter values
        summary["Platter1"] = (
            summary["Red Call"] + summary["Encroaching1"]
        )

        summary["Platter2"] = (
            summary["Platter1"] + summary["Encroaching2"]
        )

        summary["Platter3"] = (
            summary["Platter2"] + summary["Encroaching3"]
        )

        # 5. Define output column order
        col_order = [
            "ASP",
            "Circle",
            "Red Call",
            "Encroaching1",
            "Platter1",
            "Encroaching2",
            "Platter2",
            "Encroaching3",
            "Platter3"
        ]

        summary = summary[col_order]

        # 6. Sort detailed rows by Red Call descending
        summary = summary.sort_values(
            "Red Call",
            ascending=False
        ).reset_index(drop=True)

        # 7. Helper function to generate total rows
        def create_total_row(data, asp_label):
            numeric_cols = [
                "red_call_flag",
                "enc1_flag",
                "enc2_flag",
                "enc3_flag"
            ]

            totals = data[numeric_cols].sum()

            row = pd.DataFrame([{
                "ASP": asp_label,
                "Circle": "",
                "Red Call": totals["red_call_flag"],
                "Encroaching1": totals["enc1_flag"],
                "Encroaching2": totals["enc2_flag"],
                "Encroaching3": totals["enc3_flag"]
            }])

            row["Platter1"] = (
                row["Red Call"] + row["Encroaching1"]
            )

            row["Platter2"] = (
                row["Platter1"] + row["Encroaching2"]
            )

            row["Platter3"] = (
                row["Platter2"] + row["Encroaching3"]
            )

            return row[col_order]

        # 8. Total excluding TBR
        total_excl_row = create_total_row(
            merged_data1,
            "Total (Excl TBR)"
        )

        # 9. TBR total
        if not tbr_data.empty:
            tbr_row = create_total_row(
                tbr_data,
                "TO_BE_REJECTED"
            )
        else:
            tbr_row = pd.DataFrame(columns=col_order)

        # 10. Grand total including TBR
        grand_total_row = create_total_row(
            merged_data,
            "Grand Total"
        )

        # 11. Combine all rows
        summary = pd.concat(
            [
                summary,
                total_excl_row,
                tbr_row,
                grand_total_row
            ],
            ignore_index=True
        )

        # 12. Get or create worksheet
        worksheet_name = "ASP Platter"

        try:
            worksheet = spreadsheet.worksheet(worksheet_name)

        except gspread.WorksheetNotFound:
            worksheet = spreadsheet.add_worksheet(
                title=worksheet_name,
                rows=5000,
                cols=30
            )

        # 13. Clear previous report
        worksheet.clear()

        # 14. Prepare data for Google Sheets
        data_to_write = (
            [summary.columns.tolist()]
            + summary.astype(str).values.tolist()
        )

        # 15. Upload report
        worksheet.update(
            values=data_to_write,
            range_name="A1",
            value_input_option="RAW"
        )

        show_popup(
            "Companynamewise platter report created successfully!",
            type="success"
        )

    except Exception as e:
        print(
            f"Error in companynamewise platter function: {e}"
        )

        show_popup(
            f"Error creating companynamewise platter report: {e}",
            type="error"
        )


def apply_formatting(workbook, worksheet, summary, title_text):
    try:
        # 1. Base Setup & Configuration Measurements
        num_cols = len(summary.columns)  # Dynamically gets the total number of columns
        num_rows = len(summary)          # Total number of data rows

        # Formats
        fmt_header     = workbook.add_format({'bold': True, 'bg_color': '#FFFF00', 'border': 1, 'align': 'center'})
        fmt_main_title = workbook.add_format({'bold': True, 'bg_color': '#FFFF00', 'border': 1, 'align': 'center', 'font_size': 14})
        fmt_red        = workbook.add_format({'bold': True, 'bg_color': "#FF0000", 'border': 1, 'align': 'center'})
        fmt_orange     = workbook.add_format({'bg_color': "#FFBF00", 'border': 1, 'align': 'center', 'bold': True})
        fmt_green      = workbook.add_format({'bg_color': "#8BF58B", 'border': 1, 'align': 'center', 'bold': True})
        fmt_white      = workbook.add_format({'border': 1, 'align': 'center', 'bold': True})
        fmt_total      = workbook.add_format({'bold': True, 'bg_color': '#1F4E79', 'font_color': '#FFFFFF', 'border': 1, 'align': 'center'})
        fmt_black      = workbook.add_format({'bold': True, 'bg_color':"#5C5959",'border':1, 'align': 'center', 'font_color': '#FFFFFF'})

        # 2. Write Dynamic Main Title Block
        report_date = datetime.now().strftime("%d-%b-%Y")
        worksheet.merge_range(0, 0, 0, num_cols - 1, f"{title_text} --- {report_date}", fmt_main_title)

        # 3. Write Column Headers Dynamically
        for col_num, value in enumerate(summary.columns.values):
            worksheet.write(1, col_num, value, fmt_header)

        # 4. Iterate and Format Cells Dynamically
        for row_num in range(2, num_rows + 2):
            df_row_idx = row_num - 2
            
            # Check if this row is the summary total marker row
            status_value = str(summary.iloc[df_row_idx, 0]).upper()
            is_total = "TOTAL" in status_value

            for col_num in range(num_cols):
                value = summary.iloc[df_row_idx, col_num]

                if is_total:
                    worksheet.write(row_num, col_num, value, fmt_total)
                else:
                    # Fetch the column name for the current iteration and lower-case it
                    col_name = str(summary.columns[col_num]).lower()
                    
                    # Apply formatting dynamically based on header text matches
                    if "red call" in col_name:
                        fmt = fmt_red
                    elif "encroaching" in col_name:
                        fmt = fmt_orange
                    elif "platter" in col_name:
                        fmt = fmt_green
                    elif "black calls" in col_name:
                        fmt = fmt_black
                    else:
                        fmt = fmt_white  # Default formatting fallback (e.g., for the 'circle' column)
                        
                    worksheet.write(row_num, col_num, value, fmt)
                    
        # 5. Dynamically Autoscale and Set All Column Widths
        worksheet.set_column(0, num_cols - 1, 18)

    except Exception as e:
        print(f"Error in Formatting {worksheet} is : {e}")
        show_popup(f"Error in Formatting {worksheet} is : {e}", type="error")


def apply_tracker_excel_formatting(workbook, worksheet, df, title_text):
    try:
        # --- Formats ---
        fmt_title   = workbook.add_format({'bold': True, 'bg_color': "#EA98B9", 'border': 1, 'align': 'center', 'font_size': 14})
        fmt_header  = workbook.add_format({'bold': True, 'bg_color': "#8CB2ED", 'border': 1, 'align': 'center'})
        fmt_default = workbook.add_format({'bold': True, 'bg_color': "#F2E7DE", 'border': 1, 'align': 'center'})
        fmt_green   = workbook.add_format({'bg_color': '#8BF58B', 'border': 1, 'align': 'center', 'bold': True})
        fmt_blue    = workbook.add_format({'bg_color': '#63B3ED', 'border': 1, 'align': 'center', 'bold': True})

        # Single format for entire Total row
        fmt_total   = workbook.add_format({'bold': True, 'bg_color': '#1F4E79', 'font_color': '#FFFFFF', 'border': 1, 'align': 'center'})

        headers  = df.columns.tolist()
        num_cols = len(headers)
        total_row_idx = len(df) - 1   # Last row = Total row

        # --- Merge title row across all columns ---
        last_col_letter = chr(ord('A') + num_cols - 1)
        report_date = datetime.now().strftime("%d-%b-%Y")
        worksheet.merge_range(f'A1:{last_col_letter}1', f"{title_text} --- {report_date}", fmt_title)

        # --- Write headers in row 2 ---
        for col_idx, col_name in enumerate(headers):
            worksheet.write(1, col_idx, col_name, fmt_header)

        # --- Find P1 and P2 column indices ---
        p1_cols = [i for i, h in enumerate(headers) if h.endswith("P1")]
        p2_cols = [i for i, h in enumerate(headers) if h.endswith("P2")]

        # --- Write data rows with conditional formatting ---
        for row_idx in range(len(df)):
            is_total = (row_idx == total_row_idx)   # Check if Total row

            for col_idx in range(num_cols):
                value = df.iloc[row_idx, col_idx]

                # Total row → same color for all columns
                if is_total:
                    fmt = fmt_total

                elif col_idx in p1_cols:
                    pair_idx = p1_cols.index(col_idx)
                    p2_idx   = p2_cols[pair_idx] if pair_idx < len(p2_cols) else None
                    try:
                        p1_val = int(float(value))
                        p2_val = int(float(df.iloc[row_idx, p2_idx])) if p2_idx else 1
                    except:
                        p1_val, p2_val = 1, 1

                    if p1_val == 0 and p2_val == 0:
                        fmt = fmt_green
                    elif p1_val == 0:
                        fmt = fmt_blue
                    else:
                        fmt = fmt_default

                elif col_idx in p2_cols:
                    pair_idx = p2_cols.index(col_idx)
                    p1_idx   = p1_cols[pair_idx] if pair_idx < len(p1_cols) else None
                    try:
                        p2_val = int(float(value))
                        p1_val = int(float(df.iloc[row_idx, p1_idx])) if p1_idx else 1
                    except:
                        p1_val, p2_val = 1, 1

                    if p1_val == 0 and p2_val == 0:
                        fmt = fmt_green
                    # elif p1_val == 0:
                    #     fmt = fmt_blue
                    else:
                        fmt = fmt_default

                else:
                    fmt = fmt_default

                worksheet.write(row_idx + 2, col_idx, str(value), fmt)

        # --- Set column widths ---
        worksheet.set_column(0, 0, 12)
        worksheet.set_column(1, 1, 15)
        worksheet.set_column(2, num_cols - 1, 12)

    except Exception as e:
        print(f"Error in apply_tracker_excel_formatting: {e}")
        show_popup(f"Error in tracker Excel formatting: {e}", type="error")


def fetch_and_format_report():
    try:
        spreadsheet = connect_gsheet()
        output = io.BytesIO()

        # Regular sheets with standard formatting
        sheet_configs = [
            {"sheet": "Daily Circlewise Platter", "title": "All Circlewise Platter And Targets"},
            {"sheet" : "ASP Platter", "title": "ASP wise Platter Report"},
            {"sheet": "Statuswise Platter",        "title": "Statuswise Platter And Targets"},
            # {"sheet": "RAN_C_DWC",              "title": "RAN_C_DWC"},
            {"sheet": "PDNA",                      "title": "PDNA"},
            # {"sheet": "RAN_CN_DUE",                "title": "RAN_C/D_CN_DUE Calls On The Platter And Targets"},
            # {"sheet": "WORK_ALLOCATED","title": "WORK_ALLOCATED Calls On The Platter And Targets"},
            # {"sheet": "Dealer Platter",            "title": "Dealer Circlewise Platter And Targets"},
            {"sheet": "Circle_Agewise_Report",            "title": "Circle Agewise Platter"},
            {"sheet": "circlewise_24+platter",            "title": "Circlewise Red-Black Call Platter"},
            {"sheet": "statuswise_24+platter",            "title": "Statuswise Red-Black Call Platter"},
        ]

        with pd.ExcelWriter(output, engine="xlsxwriter") as writer:

            # --- Standard sheets ---
            for config in sheet_configs:
                sheet_name = config["sheet"]
                title_text = config["title"]
                try:
                    ws       = spreadsheet.worksheet(sheet_name)
                    raw_data = ws.get_all_values()

                    if not raw_data or len(raw_data) < 2:
                        print(f"No data found in sheet: {sheet_name}")
                        continue

                    df = pd.DataFrame(raw_data[1:], columns=raw_data[0])
                    print("Columns in dataframe are:", df.columns)
                    # Convert numeric columns

                    red_call_cols = [
                        i for i, col in enumerate(df.columns)
                        if "red call" in str(col).lower()
                    ]

                    if red_call_cols:
                        red_call_col = red_call_cols[0]
                        print("Red Call column index:", red_call_col)
                    else:
                        print("No column containing 'Red Call' found.")

                    for col in df.columns[red_call_col:]:
                        df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0).astype(int)

                    df.to_excel(writer, sheet_name=sheet_name, index=False, startrow=1)
                    apply_formatting(writer.book, writer.sheets[sheet_name], df, title_text)
                    print(f"✅ Sheet written: {sheet_name}")

                except gspread.WorksheetNotFound:
                    print(f"⚠️ Sheet not found, skipping: {sheet_name}")
                    continue


            # --------------------------------------------------
            # 3. Red-Black Call sheets (Excel-only formatting)
            # --------------------------------------------------

            redblack_configs = [
                {
                    "sheet": "Circlewise_RedBlackCall_Platter",
                    "title": "Circlewise Red-Black Call Platter"
                },
                {
                    "sheet": "Statuswise_RedBlackCall_Platter",
                    "title": "Teamwise Statuswise Red-Black Call Platter"
                }
            ]

            for config in redblack_configs:

                sheet_name = config["sheet"]
                title_text = config["title"]

                try:
                    ws = spreadsheet.worksheet(sheet_name)
                    raw_data = ws.get_all_values()

                    if not raw_data:
                        print(f"No data found in sheet: {sheet_name}")
                        continue

                    # Preserve original layout, including blank rows
                    df = pd.DataFrame(raw_data)

                    # Export without adding or changing headers
                    df.to_excel(
                        writer,
                        sheet_name=sheet_name,
                        index=False,
                        header=False,
                        startrow=0
                    )

                    # Apply formatting only to Excel
                    format_redBlackCall_excel_sheet(
                        writer.book,
                        writer.sheets[sheet_name],
                        df,
                        title_text
                    )

                    print(f"Red-Black Call sheet written: {sheet_name}")

                except gspread.WorksheetNotFound:
                    print(f"Sheet not found, skipping: {sheet_name}")
                    continue

            # --- Tracker sheet (special formatting) ---
            try:
                tracker_ws   = spreadsheet.worksheet("Tracker")
                tracker_data = tracker_ws.get_all_values()

                if tracker_data and len(tracker_data) >= 2:
                    tracker_df = pd.DataFrame(tracker_data[1:], columns=tracker_data[0])

                    # 1. Safely check for fixed lead columns (case-insensitive match if needed)
                    lead_cols = [c for c in ["Date", "Circle"] if c in tracker_df.columns]

                    # 2. Extract p1, p2, p3 columns dynamically without duplicating code
                    p_cols = []
                    for prefix in ["p1", "p2", "p3"]:
                        cols = [
                            c
                            for c in tracker_df.columns
                            if prefix in c.lower() and c not in lead_cols
                        ]
                        p_cols.extend(cols)
                        print(f"{prefix} columns are:", cols)

                    # 3. Combine ordered columns while catching remaining uncategorized columns
                    col_order = lead_cols + p_cols
                    remaining_cols = [c for c in tracker_df.columns if c not in col_order]
                    final_order = col_order + remaining_cols

                    # 4. Reorder and export safely
                    tracker_df = tracker_df[final_order]
                    tracker_df.to_excel(
                        writer, sheet_name="Tracker", index=False, startrow=1
                    )
                # if tracker_data and len(tracker_data) >= 2:
                #     tracker_df = pd.DataFrame(tracker_data[1:], columns=tracker_data[0])
                #     tracker_df.to_excel(writer, sheet_name="Tracker", index=False, startrow=1)

                    # ✅ Use special tracker formatting
                    apply_tracker_excel_formatting(
                        writer.book,
                        writer.sheets["Tracker"],
                        tracker_df,
                        "Daily Tracker"
                    )
                    print("✅ Tracker sheet written")
                else:
                    print("⚠️ No data in Tracker sheet")

            except gspread.WorksheetNotFound:
                print("⚠️ Tracker sheet not found, skipping")

            # ----- Detailed Raw Data -----
            try:
                raw_ws = spreadsheet.worksheet("Detailed_Data")
                raw_data = raw_ws.get_all_values()
                
                if raw_data and len(raw_data) >= 2:
                    raw_df = pd.DataFrame(raw_data[1:], columns=raw_data[0])

                    raw_df = raw_df[["circle","status_code","service_id", "customer_name","phone1","company_name","provider_phone1","age_reg_days","age_update_days","category"]]

                    raw_df = raw_df[(raw_df["category"] == "Red Call") | (raw_df["category"] == "Encroaching1") | (raw_df["category"] == "Encroaching2")]

                    raw_df = raw_df[raw_df["category"].isin(["Red Call", "Encroaching1", "Encroaching2"])]

                    raw_df["category"] = pd.Categorical(
                        raw_df["category"],
                        categories=["Red Call", "Encroaching1", "Encroaching2"],
                        ordered=True
                    )

                    raw_df= raw_df.sort_values("category")

                    raw_df.to_excel(writer, sheet_name="Raw_Data", index=False)
                    print("✅ Raw Data sheet written")
                else:
                    print("No raw data found !!")

            except  gspread.WorksheetNotFound:
                print("⚠️ Detailed_Data sheet not found, skipping")


            # ----- All Raw Data -----
            try:
                raw_ws = spreadsheet.worksheet("All_Data")
                raw_data = raw_ws.get_all_values()
                        
                if raw_data and len(raw_data) >= 2:
                    raw_df = pd.DataFrame(raw_data[1:], columns=raw_data[0])
        
                    raw_df = raw_df[["circle","status_code","service_id", "customer_name","phone1","company_name","provider_phone1","age_reg_days","age_update_days","call_category24+"]]
        
                    raw_df = raw_df[(raw_df["call_category24+"] == "Black Call")]
        
                    raw_df = raw_df[raw_df["call_category24+"].isin(["Black Call"])]
        
                    raw_df["call_category24+"] = pd.Categorical(
                        raw_df["call_category24+"],
                        categories=["Black Call"],
                        ordered=True
                    )
        
                    raw_df= raw_df.sort_values("call_category24+")
        
                    raw_df.to_excel(writer, sheet_name="Black_Calls_Raw_Data", index=False)
                    print("✅ Raw Data sheet written")
                else:
                    print("No raw data found !!")
        
            except  gspread.WorksheetNotFound:
                print("⚠️ All_Data sheet not found, skipping")

            

        show_popup("Platter report ready to download!", type="success")
        return output.getvalue()

    except Exception as e:
        print(f"Error in fetch_and_format_report: {e}")
        show_popup(f"Error generating report: {e}", type="error")
        return None


def send_email(sender_email, app_password, recipient_email, cc_emails, file_bytes):
    IST = pytz.timezone('Asia/Kolkata')
    msg = MIMEMultipart()
    msg['From'] = sender_email

    # Ensure recipient_email is list
    if isinstance(recipient_email, str):
        recipient_email = [recipient_email]

    if isinstance(cc_emails, str):
        cc_emails = [cc_emails]

    # Set headers properly
    msg['To'] = ", ".join(recipient_email)
    msg['Cc'] = ", ".join(cc_emails)
    msg["Subject"] = "Daily Platter Report"

    # Email body
    html = "<html><body>Hello, <p>PFA report.</p></body></html>"
    msg.attach(MIMEText(html, "html"))

    # 📎 Attachment
    attachment = MIMEApplication(file_bytes, _subtype="xlsx")
    attachment.add_header(
        'Content-Disposition',
        'attachment',
        # filename="service_platter_report.xlsx"
        filename=f"service_platter_report_{datetime.now(IST).strftime('%Y%m%d_%H%M')}.xlsx"
    )
    msg.attach(attachment)

    # Combine all recipients
    all_recipients = recipient_email + cc_emails

    try:

        server = smtplib.SMTP("smtp.gmail.com", 587)
        server.ehlo()
        server.starttls()
        server.ehlo()
        server.login(sender_email, app_password)
        print("Login successful...!!!")
        server.sendmail(sender_email, all_recipients, msg.as_string())

        print("✅ Email sent with attachment!")

    except Exception as e:
        print(f"❌ Error: {e}")

    finally:
        try:
            server.quit()
        except:
            pass



# import io
# import sys
# import time
# import pytz
# import pandas as pd
# import streamlit as st
# from datetime import datetime
# from streamlit_gsheets import GSheetsConnection
# import gspread
# from google.oauth2.service_account import Credentials
# import smtplib
# from email.mime.multipart import MIMEMultipart
# from email.mime.text import MIMEText
# from email.mime.application import MIMEApplication
# import numpy as np

# # To create connection
# def get_gsheet_conn():

#     creds_dict = {
#         "type": st.secrets["connections"]["gsheets"]["type"],
#         "project_id": st.secrets["connections"]["gsheets"]["project_id"],
#         "private_key_id": st.secrets["connections"]["gsheets"]["private_key_id"],
#         "private_key": st.secrets["connections"]["gsheets"]["private_key"],
#         "client_email": st.secrets["connections"]["gsheets"]["client_email"],
#         "client_id": st.secrets["connections"]["gsheets"]["client_id"],
#         "auth_uri": st.secrets["connections"]["gsheets"]["auth_uri"],
#         "token_uri": st.secrets["connections"]["gsheets"]["token_uri"],
#     }

#     scopes = [
#         "https://www.googleapis.com/auth/spreadsheets",
#         "https://www.googleapis.com/auth/drive"
#     ]

#     creds = Credentials.from_service_account_info(creds_dict, scopes=scopes)
#     client = gspread.authorize(creds)
#     return client

# def connect_gsheet():
#     try:
#         # Google sheet Connection  
#         client = get_gsheet_conn()
#         SPREADSHEET_ID = "1XlKbbbdJ3ySHwDxm_liTTOQf1QhliJHsFFdIz_r-CDY"
#         spreadsheet = client.open_by_key(SPREADSHEET_ID)
#         print("Connection successful...!!!")
#         return spreadsheet
#     except Exception as e:
#         print(f"Unable to connect google sheet: {e}")
#         show_popup(f"Unable to connect google sheet: {e}", type="error")
        

# def show_popup(message, type = "success"):
#     if type == "success":
#         st.toast(f"✅ {message}")
#     elif type == "error" :
#         st.toast(f"❌ {message}")
#     elif type == "warning":
#         st.toast(f"⚠️ {message}")
#     elif type == "info":
#         st.toast(f"ℹ️ {message}")

# def upload_norms_data(file):
#     try:
#         spreadsheet = connect_gsheet()
#         norms_data = pd.read_excel(file)

#         if norms_data.empty:
#             show_popup("No data found in uploaded Excel file!", type="warning")
#             return

#         # Normalize column names
#         norms_data.columns = norms_data.columns.str.lower().str.replace(" ", "_").str.strip()

#         # Validate required columns
#         required_cols = ["status", "norms", "number", "team"]
#         missing_cols = [col for col in required_cols if col not in norms_data.columns]
        
#         if missing_cols:
#             raise KeyError(f"Missing required column(s): {', '.join(missing_cols)}")

#         # Open or create worksheet dynamically based on dataset dimensions
#         try:
#             normsData_worksheet = spreadsheet.worksheet("Norms_Data")
#         except gspread.WorksheetNotFound:
#             normsData_worksheet = spreadsheet.add_worksheet(
#                 title="Norms_Data", 
#                 rows=len(norms_data) + 100, 
#                 cols=len(norms_data.columns) + 5
#             )

#         # Clear existing content
#         normsData_worksheet.clear()

#         # Prepare data matrix
#         data_to_write = [norms_data.columns.tolist()] + norms_data.fillna("").astype(str).values.tolist()

#         # Fixed: Standard gspread update call requiring explicit 'range_name'
#         normsData_worksheet.update("A1", data_to_write)
#         show_popup("Data stored in the main database!", type="success")

#     except Exception as e:
#         print(f"Error while uploading norms data: {e}")
#         show_popup(f"Error while uploading norms data: {e}", type="error")

# # def calculate_working_days_age(start_dates, end_dates, holidays_list):

# #     # Standardize input dates to datetime format
# #     start_series = pd.to_datetime(start_dates)
# #     end_series = pd.to_datetime(end_dates)
    
# #     # Standardize holiday list to DatetimeIndex
# #     holiday_index = pd.to_datetime(holidays_list)
    
# #     age_list = []
    
# #     for start, end in zip(start_series, end_series):
# #         if pd.isna(start) or pd.isna(end) or start > end:
# #             age_list.append(None)
# #             continue
            
# #         # Generate working days range (Mon-Sat, excluding holidays)
# #         bus_days = pd.bdate_range(
# #             start=start, 
# #             end=end, 
# #             freq='C',  # Custom business day
# #             weekmask='Mon Tue Wed Thu Fri Sat', 
# #             holidays=holiday_index
# #         )
        
# #         # Subtract 1 so same-day transactions evaluate to 0 days elapsed
# #         age_list.append(max(0, len(bus_days) - 1))
        
# #     return pd.Series(age_list, index=start_series.index)

# # def func1(raw_file):
# #     try:
# #         spreadsheet = connect_gsheet()

# #         # Open or create the worksheet
# #         try:
# #             detailData_worksheet = spreadsheet.worksheet("Detailed_Data")
# #         except gspread.WorksheetNotFound:
# #             detailData_worksheet = spreadsheet.add_worksheet("Detailed_Data", rows=5000, cols=30)
            
# #         # Clear existing data and write fresh
# #         detailData_worksheet.clear()

# #         data = pd.read_excel(raw_file)
# #         data.columns = data.columns.str.lower().str.replace(" ","_").str.replace(".", "_").str.strip()
# #         # To select the subset of the dataframe from the complete data
# #         selected_columns = ["service_id","customer_name","company_name","circle", "customer_type", "call_date", "status_updated_date", "status_code","phone1","provider_phone1"]
# #         data = data[selected_columns]
# #         data["service_id"] = data["service_id"].astype(str)

# #         # 1. Fetch holidays from Google Sheets
# #         try:
# #             holiday_worksheet = spreadsheet.worksheet("Holiday_List")
# #             holiday_df = pd.DataFrame(holiday_worksheet.get_all_records())
# #             holiday_df.columns = holiday_df.columns.str.lower().str.strip()
# #             holidays = pd.to_datetime(holiday_df["date"]).tolist()
# #         except Exception as holiday_err:
# #             print(f"Warning: Could not fetch holidays, proceeding without them: {holiday_err}")
# #             holidays = []

# #         # 2. Normalize dates
# #         data["call_date"] = pd.to_datetime(data["call_date"]).dt.normalize()
# #         data["status_updated_date"] = pd.to_datetime(data["status_updated_date"]).dt.normalize()

# #         todayDate = pd.to_datetime('today').date()
# #         data["today_date"] = pd.to_datetime(todayDate)

# #         # 3. Calculate business age in days (excluding Sundays and Holidays)
# #         # data["age_reg_days"] = calculate_working_days_age(
# #         #     data["call_date"], 
# #         #     data["today_date"], 
# #         #     holidays
# #         # )

# #         data["age_from_call_reg"] = data["today_date"] - data["call_date"]
# #         data["age_reg_days"] = data["age_from_call_reg"].dt.days 
        
# #         data["age_update_days"] = calculate_working_days_age(
# #             data["status_updated_date"], 
# #             data["today_date"], 
# #             holidays
# #         )

# #         # data["call_date"] = pd.to_datetime(data["call_date"]).dt.normalize()
# #         # data["status_updated_date"] = pd.to_datetime(data["status_updated_date"]).dt.normalize()

# #         # todayDate = pd.to_datetime('today').date()

# #         # data["today_date"] = pd.to_datetime(todayDate)
# #         # data["age_from_call_reg"] = data["today_date"] - data["call_date"]
# #         # data["age_from_call_update"] = data["today_date"] - data["status_updated_date"]

# #         # data["age_reg_days"] = data["age_from_call_reg"].dt.days 
# #         # data["age_update_days"] = data["age_from_call_update"].dt.days

# #         # Open or create the worksheet
# #         try:
# #             mainData_worksheet = spreadsheet.worksheet("main_Data")
# #         except gspread.WorksheetNotFound:
# #             mainData_worksheet = spreadsheet.add_worksheet("main_Data", rows=5000, cols=30)
            
# #         # Clear existing data and write fresh
# #         mainData_worksheet.clear()

# #         if data is not None and not data.empty:
            
# #             # Convert DataFrame to list of lists
# #             # data_to_write = [merged_data.columns.tolist()] + merged_data.astype(str).values.tolist()
# #             data_to_write = [data.columns.tolist()] + data.fillna("").astype(str).values.tolist()
# #             mainData_worksheet.update(data_to_write)
            
# #             show_popup("Data stored in the main database", type = "success")
# #         else:
# #             show_popup("No data found to add in main database...!", type = "info")


# #         data = data[data["call_date"].dt.date != todayDate]
# #         data = data[data["circle"].str.lower().str.strip() != "india"]

# #         # status_data = pd.read_excel(statuswise_file)
# #         norms_worksheet = spreadsheet.worksheet("Norms_Data")
# #         norms_data = norms_worksheet.get_all_records()
# #         status_data = pd.DataFrame(norms_data)

# #         status_data.columns = status_data.columns.str.lower().str.strip().str.replace(" ", "_")

# #         merged_data = data.merge(status_data[["status","team", "number"]], left_on= "status_code", right_on="status", how= "left")
        
# #         # Adding filter on teams, choosing customer xperience
# #         merged_data = merged_data[merged_data["team"].str.lower().str.strip() == "customer xperience"]
 

# #         # def assign_category(row):
# #         #     status = str(row["status"]).strip().lower()
# #         #     num = row["number"]
# #         #     if pd.isna(num): return ""
# #         #     age = row["age_reg_days"] if status in ["open", "work_allocated"] else row["age_update_days"]
# #         #     if pd.isna(age): return ""

# #         #     if age > num: return "Red Call"
# #         #     elif age == num: return "Encroaching1"
# #         #     elif age == num - 1: return "Encroaching2"
# #         #     return ""

# #         def assign_category(row):
# #             status = str(row["status"]).strip().lower()
# #             num = row["number"]

# #             if pd.isna(num):
# #                 return ""

# #             # Select correct age column
# #             age = row["age_reg_days"] if status in ["open", "work_allocated"] else row["age_update_days"]

# #             if pd.isna(age):
# #                 return ""

# #             # Special condition
# #             if status in ["open_rejected_false", "open_completed_false"]:
# #                 if age >= num:
# #                     return "Red Call"
# #                 return ""

# #             # Default logic
# #             if age > num:
# #                 return "Red Call"
# #             elif age == num:
# #                 return "Encroaching1"
# #             elif age == num - 1:
# #                 return "Encroaching2"
# #             elif age == num - 2:
# #                 return "Encroaching3"
# #             return ""

# #         merged_data["category"] = merged_data.apply(assign_category, axis=1)
# #         merged_data["red_call_flag"] = (merged_data["category"] == "Red Call").astype(int)
# #         merged_data["enc1_flag"] = (merged_data["category"] == "Encroaching1").astype(int)
# #         merged_data["enc2_flag"] = (merged_data["category"] == "Encroaching2").astype(int)
# #         merged_data["enc3_flag"] = (merged_data["category"] == "Encroaching3").astype(int)

# #         # To add 7+ and 15+ calls category
# #         merged_data["age_reg_days"] = merged_data["age_from_call_reg"].dt.days.fillna(0).astype(int)
        
# #         # # Correct: create boolean flag columns, cast True/False to 0/1
# #         # merged_data["7+_calls"]  = ((merged_data["age_reg_days"] > 7)  & (merged_data["age_reg_days"] <= 14)).astype(int)

# #         # merged_data["14+_calls"] = (merged_data["age_reg_days"] > 14).astype(int)
# #         # To write data in google sheet
# #         if merged_data is not None and not merged_data.empty:
            
# #             # Convert DataFrame to list of lists
# #             # data_to_write = [merged_data.columns.tolist()] + merged_data.astype(str).values.tolist()
# #             data_to_write = [merged_data.columns.tolist()] + merged_data.fillna("").astype(str).values.tolist()
# #             detailData_worksheet.update(data_to_write)
            
# #             show_popup("Data stored in the database", type = "success")
# #         else:
# #             show_popup("No data found after filtering...!", type = "info")
# #         return merged_data

# #     except Exception as e:
# #         print(f"Error in func1: {e}")
# #         show_popup(f"Error in function is: {e}", type= "error")


# # Calculating actual age between two dates without considering holidays

# def func1(raw_file):
#     try:
#         spreadsheet = connect_gsheet()

#         # Open or create the worksheet
#         try:
#             detailData_worksheet = spreadsheet.worksheet("Detailed_Data")
#         except gspread.WorksheetNotFound:
#             detailData_worksheet = spreadsheet.add_worksheet("Detailed_Data", rows=5000, cols=30)
            
#         # Clear existing data and write fresh
#         detailData_worksheet.clear()

#         data = pd.read_excel(raw_file)
#         data.columns = data.columns.str.lower().str.replace(" ","_").str.replace(".", "_").str.strip()
#         # To select the subset of the dataframe from the complete data
#         selected_columns = ["service_id","customer_name","company_name","circle", "customer_type", "call_date", "status_updated_date", "status_code","phone1","provider_phone1"]
#         data = data[selected_columns]
#         data["service_id"] = data["service_id"].astype(str)
#         data["call_date"] = pd.to_datetime(data["call_date"]).dt.normalize()
#         data["status_updated_date"] = pd.to_datetime(data["status_updated_date"]).dt.normalize()

#         todayDate = pd.to_datetime('today').date()

#         data["today_date"] = pd.to_datetime(todayDate)
#         data["age_from_call_reg"] = data["today_date"] - data["call_date"]
#         data["age_from_call_update"] = data["today_date"] - data["status_updated_date"]

#         data["age_reg_days"] = data["age_from_call_reg"].dt.days 
#         data["age_update_days"] = data["age_from_call_update"].dt.days

#         # Open or create the worksheet
#         try:
#             mainData_worksheet = spreadsheet.worksheet("main_Data")
#         except gspread.WorksheetNotFound:
#             mainData_worksheet = spreadsheet.add_worksheet("main_Data", rows=5000, cols=30)
            
#         # Clear existing data and write fresh
#         mainData_worksheet.clear()

#         if data is not None and not data.empty:
            
#             # Convert DataFrame to list of lists
#             # data_to_write = [merged_data.columns.tolist()] + merged_data.astype(str).values.tolist()
#             data_to_write = [data.columns.tolist()] + data.fillna("").astype(str).values.tolist()
#             mainData_worksheet.update(data_to_write)
            
#             show_popup("Data stored in the main database", type = "success")
#         else:
#             show_popup("No data found to add in main database...!", type = "info")


#         data = data[data["call_date"].dt.date != todayDate]
#         data = data[data["circle"].str.lower().str.strip() != "india"]

#         # status_data = pd.read_excel(statuswise_file)
#         norms_worksheet = spreadsheet.worksheet("Norms_Data")
#         norms_data = norms_worksheet.get_all_records()
#         status_data = pd.DataFrame(norms_data)

#         status_data.columns = status_data.columns.str.lower().str.strip().str.replace(" ", "_")

#         merged_data = data.merge(status_data[["status","team", "number"]], left_on= "status_code", right_on="status", how= "left")
        
#         # Adding filter on teams, choosing customer xperience
#         merged_data = merged_data[merged_data["team"].str.lower().str.strip() == "customer xperience"]
 

#         # def assign_category(row):
#         #     status = str(row["status"]).strip().lower()
#         #     num = row["number"]
#         #     if pd.isna(num): return ""
#         #     age = row["age_reg_days"] if status in ["open", "work_allocated"] else row["age_update_days"]
#         #     if pd.isna(age): return ""

#         #     if age > num: return "Red Call"
#         #     elif age == num: return "Encroaching1"
#         #     elif age == num - 1: return "Encroaching2"
#         #     return ""

#         def assign_category(row):
#             status = str(row["status"]).strip().lower()
#             num = row["number"]

#             if pd.isna(num):
#                 return ""

#             # Select correct age column
#             age = row["age_reg_days"] if status in ["open", "work_allocated"] else row["age_update_days"]

#             if pd.isna(age):
#                 return ""

#             # Special condition
#             if status in ["open_rejected_false", "open_completed_false"]:
#                 if age >= num:
#                     return "Red Call"
#                 return ""

#             # Default logic
#             if age > num:
#                 return "Red Call"
#             elif age == num:
#                 return "Encroaching1"
#             elif age == num - 1:
#                 return "Encroaching2"
#             elif age == num - 2:
#                 return "Encroaching3"
#             return ""

#         merged_data["category"] = merged_data.apply(assign_category, axis=1)
#         merged_data["red_call_flag"] = (merged_data["category"] == "Red Call").astype(int)
#         merged_data["enc1_flag"] = (merged_data["category"] == "Encroaching1").astype(int)
#         merged_data["enc2_flag"] = (merged_data["category"] == "Encroaching2").astype(int)
#         merged_data["enc3_flag"] = (merged_data["category"] == "Encroaching3").astype(int)

#         # To add 7+ and 15+ calls category
#         merged_data["age_reg_days"] = merged_data["age_from_call_reg"].dt.days.fillna(0).astype(int)
        
#         # # Correct: create boolean flag columns, cast True/False to 0/1
#         # merged_data["7+_calls"]  = ((merged_data["age_reg_days"] > 7)  & (merged_data["age_reg_days"] <= 14)).astype(int)

#         # merged_data["14+_calls"] = (merged_data["age_reg_days"] > 14).astype(int)
#         # To write data in google sheet
#         if merged_data is not None and not merged_data.empty:
            
#             # Convert DataFrame to list of lists
#             # data_to_write = [merged_data.columns.tolist()] + merged_data.astype(str).values.tolist()
#             data_to_write = [merged_data.columns.tolist()] + merged_data.fillna("").astype(str).values.tolist()
#             detailData_worksheet.update(data_to_write)
            
#             show_popup("Data stored in the database", type = "success")
#         else:
#             show_popup("No data found after filtering...!", type = "info")
#         return merged_data

#     except Exception as e:
#         print(f"Error in func1: {e}")
#         show_popup(f"Error in function is: {e}", type= "error")


# def callAgewise_platter():
#     try:
#         # 1. Connect to Google Sheets
#         spreadsheet = connect_gsheet()

#         maindata_ws = spreadsheet.worksheet("main_Data")
#         main_data = maindata_ws.get_all_values()

#         merged_data = pd.DataFrame(main_data[1:], columns=main_data[0])
#         # Format Circle Names (Title Case & strip trailing spaces)
#         merged_data["circle"] = merged_data["circle"].astype(str).str.strip().str.title()

#         # 2. Ensure baseline tracking column is fully numeric 
#         merged_data["age_reg_days"] = pd.to_numeric(merged_data["age_reg_days"], errors='coerce').fillna(0).astype(int)

#         # 3. Create calculation DataFrame
#         df_calc = pd.DataFrame()
#         df_calc['circle'] = merged_data['circle'].replace('Nan', 'Unknown').replace('None', 'Unknown')

#         # --- 7+ BUCKET CONDITIONS (7 < age_reg_days <= 14) ---
#         is_7_to_14 = (merged_data["age_reg_days"] > 7) & (merged_data["age_reg_days"] <= 14)
        
#         # Red Call if age_reg_days > 8
#         df_calc['Red Call 7+'] = np.where(is_7_to_14 & (merged_data["age_reg_days"] > 8), 1, 0)
#         # Encroaching if age_reg_days == 8
#         df_calc['Encroaching 7+'] = np.where(is_7_to_14 & (merged_data["age_reg_days"] == 8), 1, 0)

#         # --- 14+ BUCKET CONDITIONS (age_reg_days > 14) ---
#         is_above_14 = merged_data["age_reg_days"] > 14
        
#         # Red Call if age_reg_days > 15
#         df_calc['Red Call 14+'] = np.where(is_above_14 & (merged_data["age_reg_days"] > 15), 1, 0)
#         # Encroaching if age_reg_days == 15
#         df_calc['Encroaching 14+'] = np.where(is_above_14 & (merged_data["age_reg_days"] == 15), 1, 0)

#         # 4. Group by Circle and aggregate the counts
#         report = df_calc.groupby('circle').sum().reset_index()

#         # 5. Calculate Column Totals & Append the Summary Total Row
#         totals = report.select_dtypes(include='number').sum()
#         total_row = pd.DataFrame([{'circle': 'Total', **totals.to_dict()}])
        

#         # Combine data with the summary row
#         final_report = pd.concat([report, total_row], ignore_index=True)
#         final_report = final_report.rename(columns = {"circle" : "Circle"})
#         # 6. Export to Google Sheets
#         try:
#             worksheet = spreadsheet.worksheet("Circle_Agewise_Report")
#         except Exception:
#             # Create the worksheet cleanly if it doesn't exist
#             worksheet = spreadsheet.add_worksheet(title="Circle_Agewise_Report", rows="100", cols="20")
            
#         # Clear previous data
#         worksheet.clear()
        
#         # Convert everything to standard strings and upload arrays securely
#         data_to_upload = [final_report.columns.tolist()] + final_report.fillna(0).astype(str).values.tolist()
#         worksheet.update(data_to_upload)
#         # worksheet.update('A1', data_to_upload)
        
#         print("Successfully uploaded the Circle-wise Agewise report with the new age-day rules!")

#     except Exception as e:
#         print(f"Error in callAgewise_platter: {e}")

# def circlewise_platter(merged_data):
#     try:
#         spreadsheet = connect_gsheet()

#         merged_data1 = merged_data[merged_data["status_code"] != "TO_BE_REJECTED"]

#         summary = merged_data1.groupby("circle").agg({
#             "red_call_flag": "sum", "enc1_flag": "sum", "enc2_flag": "sum", "enc3_flag": "sum"
#         }).reset_index()

#         summary = summary.rename(columns={
#             "circle": "Circle", "red_call_flag": "Red Call",
#             "enc1_flag": "Encroaching1", "enc2_flag": "Encroaching2", "enc3_flag": "Encroaching3"
#         })

#         summary["Platter1"] = summary["Red Call"] + summary["Encroaching1"]
#         summary["Platter2"] = summary["Platter1"] + summary["Encroaching2"]
#         summary["Platter3"] = summary["Platter2"] + summary["Encroaching3"]

#         col_order = ["Circle", "Red Call", "Encroaching1", "Platter1", "Encroaching2", "Platter2", "Encroaching3", "Platter3"]
#         summary = summary[col_order]

#         # Sort by Platter1 descending BEFORE adding Total row
#         summary = summary.sort_values("Platter1", ascending=False).reset_index(drop=True)

#         # Separate TBR data from original dataset
#         tbr_data = merged_data[merged_data["status_code"] == "TO_BE_REJECTED"]

#         # Aggregate TBR row
#         if not tbr_data.empty:
#             tbr_summary = tbr_data.agg({
#                 "red_call_flag": "sum",
#                 "enc1_flag": "sum",
#                 "enc2_flag": "sum",
#                 "enc3_flag": "sum"
#             })

#             tbr_row = pd.DataFrame([tbr_summary])
#             tbr_row = tbr_row.rename(columns={
#                 "red_call_flag": "Red Call",
#                 "enc1_flag": "Encroaching1",
#                 "enc2_flag": "Encroaching2",
#                 "enc3_flag": "Encroaching3"
#             })

#             tbr_row["Platter1"] = tbr_row["Red Call"] + tbr_row["Encroaching1"]
#             tbr_row["Platter2"] = tbr_row["Platter1"] + tbr_row["Encroaching2"]
#             tbr_row["Platter3"] = tbr_row["Platter2"] + tbr_row["Encroaching3"]
#             tbr_row["Circle"] = "TO_BE_REJECTED"

#             tbr_row = tbr_row[col_order]
#         else:
#             tbr_row = pd.DataFrame(columns=col_order)

#         # Total excluding TBR
#         non_tbr_data = merged_data[merged_data["status_code"] != "TO_BE_REJECTED"]

#         total_excl = non_tbr_data.agg({
#             "red_call_flag": "sum",
#             "enc1_flag": "sum",
#             "enc2_flag": "sum",
#             "enc3_flag": "sum"
#         })

#         total_excl_row = pd.DataFrame([total_excl])
#         total_excl_row = total_excl_row.rename(columns={
#             "red_call_flag": "Red Call",
#             "enc1_flag": "Encroaching1",
#             "enc2_flag": "Encroaching2",
#             "enc3_flag": "Encroaching3"
#         })

#         total_excl_row["Platter1"] = total_excl_row["Red Call"] + total_excl_row["Encroaching1"]
#         total_excl_row["Platter2"] = total_excl_row["Platter1"] + total_excl_row["Encroaching2"]
#         total_excl_row["Platter3"] = total_excl_row["Platter2"] + total_excl_row["Encroaching3"]
#         total_excl_row["Circle"] = "Total (Excl TBR)"

#         total_excl_row = total_excl_row[col_order]

#         # Grand Total (including everything)
#         grand_total = merged_data.agg({
#             "red_call_flag": "sum",
#             "enc1_flag": "sum",
#             "enc2_flag": "sum",
#             "enc3_flag": "sum"
#         })

#         grand_total_row = pd.DataFrame([grand_total])
#         grand_total_row = grand_total_row.rename(columns={
#             "red_call_flag": "Red Call",
#             "enc1_flag": "Encroaching1",
#             "enc2_flag": "Encroaching2",
#             "enc3_flag": "Encroaching3"
#         })

#         grand_total_row["Platter1"] = grand_total_row["Red Call"] + grand_total_row["Encroaching1"]
#         grand_total_row["Platter2"] = grand_total_row["Platter1"] + grand_total_row["Encroaching2"]
#         grand_total_row["Platter3"] = grand_total_row["Platter2"] + grand_total_row["Encroaching3"]
#         grand_total_row["Circle"] = "Grand Total"

#         grand_total_row = grand_total_row[col_order]

#         # FINAL STRUCTURE
#         summary = pd.concat([
#             summary,
#             total_excl_row,
#             tbr_row,
#             grand_total_row
#         ], ignore_index=True)

#         # Write to Google Sheet
#         try:
#             worksheet = spreadsheet.worksheet("Daily Circlewise Platter")
#         except gspread.WorksheetNotFound:
#             worksheet = spreadsheet.add_worksheet("Daily Circlewise Platter", rows=5000, cols=30)

#         worksheet.clear()
#         data_to_write = [summary.columns.tolist()] + summary.astype(str).values.tolist()
#         worksheet.update(data_to_write)

#         # Call tracker with circlewise summary
#         tracker(summary)

#         show_popup("Circlewise platter report created successfully!", type="success")

#     except Exception as e:
#         print(f"Error in circlewise platter function: {e}")
#         show_popup(f"Error in circlewise_platter is : {e}", type="error") 

# # def tracker(df):
# #     try:
# #         spreadsheet = connect_gsheet()
# #         # Set timezone to India
# #         IST = pytz.timezone('Asia/Kolkata')
# #         today_str = datetime.now().strftime("%Y-%m-%d")
# #         time_str  = datetime.now(IST).strftime("%H:%M")

# #         # --- Get or create Tracker worksheet ---
# #         try:
# #             worksheet = spreadsheet.worksheet("Tracker")
# #         except gspread.WorksheetNotFound:
# #             worksheet = spreadsheet.add_worksheet("Tracker", rows=1000, cols=50)

# #         # --- Read existing data (returns list of lists) ---
# #         existing_data = worksheet.get_all_values()

# #         # --- Check if first DATA row has today's date ---
# #         if not existing_data or len(existing_data) < 2 or existing_data[1][0] != today_str:
# #             worksheet.clear()
# #             existing_data = []

# #         # ================== ✅ NEW LOGIC (FILTER TILL TOTAL EXCL TBR) ==================

# #         df["Circle"] = df["Circle"].astype(str)

# #         mask_total_excl = df["Circle"].str.strip().str.upper() == "TOTAL (EXCL TBR)"

# #         if mask_total_excl.any():
# #             cutoff_index = df[mask_total_excl].index[0]
# #             df = df.loc[:cutoff_index].copy()

# #         # Rename to "Total"
# #         df["Circle"] = df["Circle"].replace({
# #             "Total (Excl TBR)": "Total",
# #             "TOTAL (EXCL TBR)": "Total"
# #         })

# #         # ============================================================================

# #         # --- Extract Circle + Platter1 + Platter2 ---
# #         platter_data = df[["Circle", "Platter1", "Platter2"]].copy()
# #         platter_data["Circle"] = platter_data["Circle"].astype(str)
# #         platter_data["Platter1"] = pd.to_numeric(platter_data["Platter1"], errors='coerce').fillna(0)
# #         platter_data["Platter2"] = pd.to_numeric(platter_data["Platter2"], errors='coerce').fillna(0)

# #         new_p1_col = f"{time_str} P1"
# #         new_p2_col = f"{time_str} P2"

# #         # Helper: push Total row(s) to the very bottom
# #         def sort_total_to_bottom(df_in):
# #             is_total = df_in["Circle"].str.strip().str.lower() == "total"
# #             return pd.concat(
# #                 [df_in[~is_total], df_in[is_total]],
# #                 ignore_index=True
# #             )

# #         if not existing_data:
# #             # --- First run ---
# #             header = ["Date", "Circle", new_p1_col, new_p2_col]
# #             rows = [header]

# #             for _, row in platter_data.iterrows():
# #                 rows.append([
# #                     today_str,
# #                     str(row["Circle"]),
# #                     str(row["Platter1"]),
# #                     str(row["Platter2"])
# #                 ])

# #             worksheet.update(rows)

# #         else:
# #             # --- Subsequent runs ---
# #             existing_df = pd.DataFrame(existing_data[1:], columns=existing_data[0])
# #             existing_df["Circle"] = existing_df["Circle"].astype(str)

# #             # Build lookup dict
# #             platter_dict = {
# #                 str(row["Circle"]): (str(row["Platter1"]), str(row["Platter2"]))
# #                 for _, row in platter_data.iterrows()
# #             }

# #             # Add new circles if any
# #             existing_circles = set(existing_df["Circle"].tolist())
# #             new_circles = [c for c in platter_dict if c not in existing_circles]

# #             if new_circles:
# #                 empty_row = {col: "0" for col in existing_df.columns}
# #                 new_rows = []

# #                 for circle in new_circles:
# #                     row = empty_row.copy()
# #                     row["Date"] = today_str
# #                     row["Circle"] = circle
# #                     new_rows.append(row)

# #                 new_rows_df = pd.DataFrame(new_rows)
# #                 existing_df = pd.concat([existing_df, new_rows_df], ignore_index=True)

# #             # Add new time columns
# #             existing_df[new_p1_col] = existing_df["Circle"].map(
# #                 lambda c: platter_dict.get(c, ("0", "0"))[0]
# #             )
# #             existing_df[new_p2_col] = existing_df["Circle"].map(
# #                 lambda c: platter_dict.get(c, ("0", "0"))[1]
# #             )

# #             # Move Total to bottom
# #             existing_df = sort_total_to_bottom(existing_df)

# #             # Convert to list
# #             updated_rows = [existing_df.columns.tolist()] + existing_df.values.tolist()

# #             # Sort based on latest P1
# #             headers = updated_rows[0]
# #             p1_indices = [i for i, h in enumerate(headers) if h.endswith("P1")]
# #             latest_p1_idx = p1_indices[-1]

# #             middle_rows = sorted(
# #                 updated_rows[1:len(updated_rows)-1],
# #                 key=lambda x: int(float(x[latest_p1_idx])) if x[latest_p1_idx] not in ("", None) else 0,
# #                 reverse=True
# #             )

# #             new_rows = [headers] + middle_rows + [updated_rows[-1]]

# #             worksheet.clear()
# #             worksheet.update(new_rows)

# #         show_popup("Tracker updated successfully!", type="success")

# #     except Exception as e:
# #         print(f"Error in tracker function is: {e}")
# #         show_popup(f"Error in tracker function is: {e}", type="error")

# # def tracker(df):
# #     try:
# #         spreadsheet = connect_gsheet()
# #         # Set timezone to India
# #         IST = pytz.timezone('Asia/Kolkata')
# #         today_str = datetime.now().strftime("%Y-%m-%d")
# #         time_str  = datetime.now(IST).strftime("%H:%M")

# #         # --- Get or create Tracker worksheet ---
# #         try:
# #             worksheet = spreadsheet.worksheet("Tracker")
# #         except gspread.WorksheetNotFound:
# #             worksheet = spreadsheet.add_worksheet("Tracker", rows=1000, cols=50)

# #         # --- Read existing data (returns list of lists) ---
# #         existing_data = worksheet.get_all_values()

# #         # --- Check if first DATA row has today's date ---
# #         if not existing_data or len(existing_data) < 2 or existing_data[1][0] != today_str:
# #             worksheet.clear()
# #             existing_data = []

# #         # ================== ✅ NEW LOGIC (FILTER TILL TOTAL EXCL TBR) ==================

# #         df["Circle"] = df["Circle"].astype(str)

# #         mask_total_excl = df["Circle"].str.strip().str.upper() == "TOTAL (EXCL TBR)"

# #         if mask_total_excl.any():
# #             cutoff_index = df[mask_total_excl].index[0]
# #             df = df.loc[:cutoff_index].copy()

# #         # Rename to "Total"
# #         df["Circle"] = df["Circle"].replace({
# #             "Total (Excl TBR)": "Total",
# #             "TOTAL (EXCL TBR)": "Total"
# #         })

# #         # ============================================================================

# #         # --- Extract Circle + Platter1 + Platter2 ---
# #         platter_data = df[["Circle", "Platter1", "Platter2", "Platter2"]].copy()
# #         platter_data["Circle"] = platter_data["Circle"].astype(str)
# #         platter_data["Platter1"] = pd.to_numeric(platter_data["Platter1"], errors='coerce').fillna(0)
# #         platter_data["Platter2"] = pd.to_numeric(platter_data["Platter2"], errors='coerce').fillna(0)
# #         platter_data["Platter3"] = pd.to_numeric(platter_data["Platter3"], errors='coerce').fillna(0)

# #         new_p1_col = f"{time_str} P1"
# #         new_p2_col = f"{time_str} P2"
# #         new_p3_col = f"{time_str} P3"

# #         # Helper: push Total row(s) to the very bottom
# #         def sort_total_to_bottom(df_in):
# #             is_total = df_in["Circle"].str.strip().str.lower() == "total"
# #             return pd.concat(
# #                 [df_in[~is_total], df_in[is_total]],
# #                 ignore_index=True
# #             )

# #         if not existing_data:
# #             # --- First run ---
# #             header = ["Date", "Circle", new_p1_col, new_p2_col, new_p3_col]
# #             rows = [header]

# #             for _, row in platter_data.iterrows():
# #                 rows.append([
# #                     today_str,
# #                     str(row["Circle"]),
# #                     str(row["Platter1"]),
# #                     str(row["Platter2"]),
# #                     str(row["Platter3"])
# #                 ])

# #             worksheet.update(rows)

# #         else:
# #             # --- Subsequent runs ---
# #             existing_df = pd.DataFrame(existing_data[1:], columns=existing_data[0])
# #             existing_df["Circle"] = existing_df["Circle"].astype(str)

# #             # Build lookup dict
# #             platter_dict = {
# #                 str(row["Circle"]): (str(row["Platter1"]), str(row["Platter2"]), str(row["Platter3"]))
# #                 for _, row in platter_data.iterrows()
# #             }

# #             # Add new circles if any
# #             existing_circles = set(existing_df["Circle"].tolist())
# #             new_circles = [c for c in platter_dict if c not in existing_circles]

# #             if new_circles:
# #                 empty_row = {col: "0" for col in existing_df.columns}
# #                 new_rows = []

# #                 for circle in new_circles:
# #                     row = empty_row.copy()
# #                     row["Date"] = today_str
# #                     row["Circle"] = circle
# #                     new_rows.append(row)

# #                 new_rows_df = pd.DataFrame(new_rows)
# #                 existing_df = pd.concat([existing_df, new_rows_df], ignore_index=True)

# #             # Add new time columns
# #             existing_df[new_p1_col] = existing_df["Circle"].map(
# #                 lambda c: platter_dict.get(c, ("0", "0", "0"))[0]
# #             )
# #             existing_df[new_p2_col] = existing_df["Circle"].map(
# #                 lambda c: platter_dict.get(c, ("0", "0", "0"))[1]
# #             )
# #             existing_df[new_p3_col] = existing_df["Circle"].map(
# #                 lambda c: platter_dict.get(c, ("0", "0", "0"))[1]
# #             )
# #             # Move Total to bottom
# #             existing_df = sort_total_to_bottom(existing_df)

# #             # Convert to list
# #             updated_rows = [existing_df.columns.tolist()] + existing_df.values.tolist()

# #             # Sort based on latest P1
# #             headers = updated_rows[0]
# #             p1_indices = [i for i, h in enumerate(headers) if h.endswith("P1")]
# #             latest_p1_idx = p1_indices[-1]

# #             middle_rows = sorted(
# #                 updated_rows[1:len(updated_rows)-1],
# #                 key=lambda x: int(float(x[latest_p1_idx])) if x[latest_p1_idx] not in ("", None) else 0,
# #                 reverse=True
# #             )

# #             new_rows = [headers] + middle_rows + [updated_rows[-1]]

# #             worksheet.clear()
# #             worksheet.update(new_rows)

# #         show_popup("Tracker updated successfully!", type="success")

# #     except Exception as e:
# #         print(f"Error in tracker function is: {e}")
# #         show_popup(f"Error in tracker function is: {e}", type="error")

        
# def tracker(df):
#     try:
#         spreadsheet = connect_gsheet()
#         # Set timezone to India
#         IST = pytz.timezone('Asia/Kolkata')
#         today_str = datetime.now().strftime("%Y-%m-%d")
#         time_str  = datetime.now(IST).strftime("%H:%M")

#         # --- Get or create Tracker worksheet ---
#         try:
#             worksheet = spreadsheet.worksheet("Tracker")
#         except gspread.WorksheetNotFound:
#             worksheet = spreadsheet.add_worksheet("Tracker", rows=1000, cols=50)

#         # --- Read existing data (returns list of lists) ---
#         existing_data = worksheet.get_all_values()

#         # --- Check if first DATA row has today's date ---
#         if not existing_data or len(existing_data) < 2 or existing_data[1][0] != today_str:
#             worksheet.clear()
#             existing_data = []

#         # ================== FILTER TILL TOTAL EXCL TBR ==================

#         df["Circle"] = df["Circle"].astype(str)

#         mask_total_excl = df["Circle"].str.strip().str.upper() == "TOTAL (EXCL TBR)"

#         if mask_total_excl.any():
#             cutoff_index = df[mask_total_excl].index[0]
#             df = df.loc[:cutoff_index].copy()

#         # Rename to "Total"
#         df["Circle"] = df["Circle"].replace({
#             "Total (Excl TBR)": "Total",
#             "TOTAL (EXCL TBR)": "Total"
#         })

#         # =================================================================

#         # --- Extract Circle + Platter1 + Platter2 + Platter3 ---
#         platter_data = df[["Circle", "Platter1", "Platter2", "Platter3"]].copy()
#         platter_data["Circle"]   = platter_data["Circle"].astype(str)
#         platter_data["Platter1"] = pd.to_numeric(platter_data["Platter1"], errors='coerce').fillna(0)
#         platter_data["Platter2"] = pd.to_numeric(platter_data["Platter2"], errors='coerce').fillna(0)
#         platter_data["Platter3"] = pd.to_numeric(platter_data["Platter3"], errors='coerce').fillna(0)

#         new_p1_col = f"{time_str} P1"
#         new_p2_col = f"{time_str} P2"
#         new_p3_col = f"{time_str} P3"

#         # Helper: push Total row(s) to the very bottom
#         def sort_total_to_bottom(df_in):
#             is_total = df_in["Circle"].str.strip().str.lower() == "total"
#             return pd.concat(
#                 [df_in[~is_total], df_in[is_total]],
#                 ignore_index=True
#             )

#         if not existing_data:
#             # --- First run ---
#             header = ["Date", "Circle", new_p1_col, new_p2_col, new_p3_col]
#             rows = [header]

#             for _, row in platter_data.iterrows():
#                 rows.append([
#                     today_str,
#                     str(row["Circle"]),
#                     str(row["Platter1"]),
#                     str(row["Platter2"]),
#                     str(row["Platter3"])
#                 ])

#             worksheet.update(rows)

#         else:
#             # --- Subsequent runs ---
#             existing_df = pd.DataFrame(existing_data[1:], columns=existing_data[0])
#             existing_df["Circle"] = existing_df["Circle"].astype(str)

#             # ✅ Fix: Backfill missing P3 columns for old timestamps (P1/P2 only structure)
#             existing_p2_cols = [col for col in existing_df.columns if col.endswith("P2")]
#             for p2_col in existing_p2_cols:
#                 timestamp = p2_col.replace(" P2", "")
#                 p3_col = f"{timestamp} P3"
#                 if p3_col not in existing_df.columns:
#                     p2_idx = existing_df.columns.tolist().index(p2_col)
#                     existing_df.insert(p2_idx + 1, p3_col, "0")

#             # Build lookup dict
#             platter_dict = {
#                 str(row["Circle"]): (str(row["Platter1"]), str(row["Platter2"]), str(row["Platter3"]))
#                 for _, row in platter_data.iterrows()
#             }

#             # Add new circles if any
#             existing_circles = set(existing_df["Circle"].tolist())
#             new_circles = [c for c in platter_dict if c not in existing_circles]

#             if new_circles:
#                 empty_row = {col: "0" for col in existing_df.columns}
#                 new_rows = []

#                 for circle in new_circles:
#                     row = empty_row.copy()
#                     row["Date"] = today_str
#                     row["Circle"] = circle
#                     new_rows.append(row)

#                 new_rows_df = pd.DataFrame(new_rows)
#                 existing_df = pd.concat([existing_df, new_rows_df], ignore_index=True)

#             # Add new time columns
#             existing_df[new_p1_col] = existing_df["Circle"].map(
#                 lambda c: platter_dict.get(c, ("0", "0", "0"))[0]
#             )
#             existing_df[new_p2_col] = existing_df["Circle"].map(
#                 lambda c: platter_dict.get(c, ("0", "0", "0"))[1]
#             )
#             existing_df[new_p3_col] = existing_df["Circle"].map(
#                 lambda c: platter_dict.get(c, ("0", "0", "0"))[2]
#             )

#             # Move Total to bottom
#             existing_df = sort_total_to_bottom(existing_df)

#             # Convert to list
#             updated_rows = [existing_df.columns.tolist()] + existing_df.values.tolist()

#             # Sort middle rows based on latest P1 (excluding header and last Total row)
#             headers = updated_rows[0]
#             p1_indices = [i for i, h in enumerate(headers) if h.endswith("P1")]
#             latest_p1_idx = p1_indices[-1]

#             middle_rows = sorted(
#                 updated_rows[1:len(updated_rows)-1],
#                 key=lambda x: int(float(x[latest_p1_idx])) if x[latest_p1_idx] not in ("", None) else 0,
#                 reverse=True
#             )

#             new_rows = [headers] + middle_rows + [updated_rows[-1]]

#             worksheet.clear()
#             worksheet.update(new_rows)

#         show_popup("Tracker updated successfully!", type="success")

#     except Exception as e:
#         print(f"Error in tracker function is: {e}")
#         show_popup(f"Error in tracker function is: {e}", type="error")
                
# def statuswise_platter(merged_data):
#     try:
#         spreadsheet = connect_gsheet()

#         summary = merged_data.groupby("status_code").agg({
#             "red_call_flag": "sum", "enc1_flag": "sum", "enc2_flag": "sum", "enc3_flag": "sum"
#         }).reset_index()

#         summary = summary.rename(columns={
#             "status_code": "Status", "red_call_flag": "Red Call",
#             "enc1_flag": "Encroaching1", "enc2_flag": "Encroaching2", "enc3_flag": "Encroaching3"
#         })

#         summary["Platter1"] = summary["Red Call"] + summary["Encroaching1"]
#         summary["Platter2"] = summary["Platter1"] + summary["Encroaching2"]
#         summary["Platter3"] = summary["Platter2"] + summary["Encroaching3"]
        
#         col_order = ["Status", "Red Call", "Encroaching1", "Platter1","Encroaching2", "Platter2","Encroaching3", "Platter3"]
#         summary = summary[col_order]

    

#         # Sort before totals
#         summary = summary.sort_values("Platter1", ascending=False).reset_index(drop=True)

#         # Separate "To Be Rejected"
#         rejected_df = summary[summary["Status"] == "TO_BE_REJECTED"]
#         remaining_df = summary[summary["Status"] != "TO_BE_REJECTED"]

#         # Ensure ONLY ONE rejected row (aggregate if needed)
#         if not rejected_df.empty:
#             rejected_sum = rejected_df.select_dtypes(include='number').sum()
#             rejected_row = pd.DataFrame([rejected_sum])
#             rejected_row["Status"] = "To Be Rejected"
#         else:
#             rejected_row = pd.DataFrame(columns=summary.columns)

#         # Total WITHOUT "To Be Rejected"
#         total_excl = remaining_df.select_dtypes(include='number').sum()
#         total_excl_row = pd.DataFrame([total_excl])
#         total_excl_row["Status"] = "Total (Excl TBR)"

#         # Grand Total INCLUDING everything
#         grand_total = summary.select_dtypes(include='number').sum()
#         grand_total_row = pd.DataFrame([grand_total])
#         grand_total_row["Status"] = "Grand Total (Incl TBR)"

#         # FINAL ORDER (this is the key part)
#         final_df = pd.concat([
#             remaining_df,
#             total_excl_row,
#             rejected_row,
#             grand_total_row
#         ], ignore_index=True)

#         summary = final_df

#         # To write data in google sheet
#         if summary is not None and not summary.empty:
#             try:
#                 worksheet = spreadsheet.worksheet("Statuswise Platter")
#             except gspread.WorksheetNotFound:
#                 worksheet = spreadsheet.add_worksheet("Statuswise Platter", rows=5000, cols=30)
            
#             # Clear existing data and write fresh
#             worksheet.clear()
            
#             # Convert DataFrame to list of lists
#             data_to_write = [summary.columns.tolist()] + summary.astype(str).values.tolist()
#             worksheet.update(data_to_write)
        
#         show_popup("Statuswise platter report created successfully!", type = "success")        
#     except Exception as e:
#         print(f"Error in statuswise_platter function : {e}")
#         show_popup(f"Error in statuswise_platter is : {e}", type = "error")


# def rancdwc_status_platter(merged_data):
#     try:
#         spreadsheet = connect_gsheet()

#         # To write data in google sheet
#         try:
#             worksheet = spreadsheet.worksheet("RAN_C_DWC")
#         except gspread.WorksheetNotFound:
#             worksheet = spreadsheet.add_worksheet("RAN_C_DWC", rows=5000, cols=30)
            
#         # Clear existing data and write fresh
#         worksheet.clear()

#         summary = merged_data[merged_data["status_code"].str.upper().str.strip() == "RAN_C_DWC"]
        
#         if not merged_data.empty:
#             summary = summary.groupby("circle").agg({
#                 "red_call_flag": "sum", "enc1_flag": "sum", "enc2_flag": "sum", "enc3_flag": "sum"
#             }).reset_index()

#             summary = summary.rename(columns={
#                 "circle": "Circle", "red_call_flag": "Red Call",
#                 "enc1_flag": "Encroaching1", "enc2_flag": "Encroaching2", "enc3_flag": "Encroaching3"
#             })

#             summary["Platter1"] = summary["Red Call"] + summary["Encroaching1"]
#             summary["Platter2"] = summary["Platter1"] + summary["Encroaching2"]
#             summary["Platter3"] = summary["Platter2"] + summary["Encroaching3"]
            
#             col_order = ["Circle", "Red Call", "Encroaching1", "Platter1","Encroaching2", "Platter2","Encroaching3", "Platter3"]
#             summary = summary[col_order]
            
#             # Droping the rows where Platter2 is zero
#             # summary= summary[summary["Platter2"] != 0]

#             # Sort by Platter1 descending BEFORE adding Total row
#             summary = summary.sort_values("Platter1", ascending=False).reset_index(drop=True)

#             totals = summary.select_dtypes(include='number').sum()
#             total_row = pd.DataFrame([totals])
#             total_row["Circle"] = "Total"
#             summary = pd.concat([summary, total_row], ignore_index=True)
            
#             # Convert DataFrame to list of lists
#             data_to_write = [summary.columns.tolist()] + summary.astype(str).values.tolist()
#             worksheet.update(data_to_write)

#             show_popup("ranc_dwc platter report created successfully!", type = "success")
#     except Exception as e:
#         print(f"Error in ranc_dwc status platter function: {e}")
#         show_popup(f"Error in ranc_dwc status platter function : {e}", type = "error")

# def pdna_status_platter(merged_data):
#     try:
#         spreadsheet = connect_gsheet()

#         # To write data in google sheet
#         # Open or create the worksheet
#         try:
#             worksheet = spreadsheet.worksheet("PDNA")
#         except gspread.WorksheetNotFound:
#             worksheet = spreadsheet.add_worksheet("PDNA", rows=5000, cols=30)
            
#         # Clear existing data and write fresh
#         worksheet.clear()

#         merged_data = merged_data[merged_data["status_code"].str.upper().str.strip() == "PART_DECLARED_NOT_AVAILABLE"]
        
#         if not merged_data.empty:
#             summary = merged_data.groupby("circle").agg({
#                 "red_call_flag": "sum", "enc1_flag": "sum", "enc2_flag": "sum", "enc3_flag": "sum"
#             }).reset_index()

#             summary = summary.rename(columns={
#                 "circle": "Circle", "red_call_flag": "Red Call",
#                 "enc1_flag": "Encroaching1", "enc2_flag": "Encroaching2", "enc3_flag": "Encroaching3"
#             })

#             summary["Platter1"] = summary["Red Call"] + summary["Encroaching1"]
#             summary["Platter2"] = summary["Platter1"] + summary["Encroaching2"]
#             summary["Platter3"] = summary["Platter2"] + summary["Encroaching3"]
            
#             col_order = ["Circle", "Red Call", "Encroaching1", "Platter1","Encroaching2", "Platter2","Encroaching3", "Platter3"]
#             summary = summary[col_order]

#             # Droping the rows where Platter2 is zero
#             # summary= summary[summary["Platter2"] != 0]

#             # Sort by Platter1 descending BEFORE adding Total row
#             summary = summary.sort_values("Platter1", ascending=False).reset_index(drop=True)
            
#             totals = summary.select_dtypes(include='number').sum()
#             total_row = pd.DataFrame([totals])
#             total_row["Circle"] = "Total"
#             summary = pd.concat([summary, total_row], ignore_index=True)
            
#             # Convert DataFrame to list of lists
#             data_to_write = [summary.columns.tolist()] + summary.astype(str).values.tolist()
#             worksheet.update(data_to_write)
            
#             show_popup("PDNA platter report created successfully!", type = "success")
#     except Exception as e:
#         print(f"Error in pdna_status_platter function is : {e}")
#         show_popup(f"Error in pdna_status_platter function : {e}", type = "error")
    
# def work_allocated_status_platter(merged_data):
#     try:
#         spreadsheet = connect_gsheet()

#         # To write data in google sheet
#         # Open or create the worksheet
#         try:
#             worksheet = spreadsheet.worksheet("WORK_ALLOCATED")
#         except gspread.WorksheetNotFound:
#             worksheet = spreadsheet.add_worksheet("WORK_ALLOCATED", rows=5000, cols=30)

#         # Clear existing data and write fresh
#         worksheet.clear()
        
#         merged_data = merged_data[(merged_data["status_code"].str.upper().str.strip() == "WORK_ALLOCATED")]
        
#         # merged_data = merged_data[(merged_data["status_code"].str.upper().str.strip() == "RAN_C_CN_DUE") | (merged_data["status_code"].str.upper().str.strip() == "WORK_IN_PROGRESS")]
        
#         if not merged_data.empty:
#             summary = merged_data.groupby("circle").agg({
#                 "red_call_flag": "sum", "enc1_flag": "sum", "enc2_flag": "sum", "enc3_flag": "sum"
#             }).reset_index()

#             summary = summary.rename(columns={
#                 "circle": "Circle", "red_call_flag": "Red Call",
#                 "enc1_flag": "Encroaching1", "enc2_flag": "Encroaching2", "enc3_flag": "Encroaching3"
#             })

#             summary["Platter1"] = summary["Red Call"] + summary["Encroaching1"]
#             summary["Platter2"] = summary["Platter1"] + summary["Encroaching2"]
#             summary["Platter3"] = summary["Platter2"] + summary["Encroaching3"]
            
#             col_order = ["Circle", "Red Call", "Encroaching1", "Platter1","Encroaching2", "Platter2","Encroaching3", "Platter3"]
#             summary = summary[col_order]

#             # Droping the rows where Platter2 is zero
#             # summary= summary[summary["Platter2"] != 0]

#             # Sort by Platter1 descending BEFORE adding Total row
#             summary = summary.sort_values("Platter1", ascending=False).reset_index(drop=True)
            
#             totals = summary.select_dtypes(include='number').sum()
#             total_row = pd.DataFrame([totals])
#             total_row["Circle"] = "Total"
#             summary = pd.concat([summary, total_row], ignore_index=True)
            
#             # Convert DataFrame to list of lists
#             data_to_write = [summary.columns.tolist()] + summary.astype(str).values.tolist()
#             worksheet.update(data_to_write)
            
#             show_popup("WORK_ALLOCATED report created successfully!", type = "success")
#     except Exception as e:
#         print(f"Error in work_allocated_status_platter function : {e}")
#         show_popup(f"Error in WORK_ALLOCATED report function : {e}", type = "error")

# def ran_cn_due_status_platter(merged_data):
#     try:
#         spreadsheet = connect_gsheet()

#         # To write data in google sheet
#         # Open or create the worksheet
#         try:
#             worksheet = spreadsheet.worksheet("RAN_CN_DUE")
#         except gspread.WorksheetNotFound:
#             worksheet = spreadsheet.add_worksheet("RAN_CN_DUE", rows=5000, cols=30)

#         # Clear existing data and write fresh
#         worksheet.clear()
        
#         merged_data = merged_data[(merged_data["status_code"].str.upper().str.strip() == "RAN_C_CN_DUE") | (merged_data["status_code"].str.upper().str.strip() == "RAN_D_CN_DUE")]
        
#         if not merged_data.empty:
#             summary = merged_data.groupby("circle").agg({
#                 "red_call_flag": "sum", "enc1_flag": "sum", "enc2_flag": "sum", "enc3_flag": "sum"
#             }).reset_index()

#             summary = summary.rename(columns={
#                 "circle": "Circle", "red_call_flag": "Red Call",
#                 "enc1_flag": "Encroaching1", "enc2_flag": "Encroaching2", "enc3_flag": "Encroaching3"
#             })

#             summary["Platter1"] = summary["Red Call"] + summary["Encroaching1"]
#             summary["Platter2"] = summary["Platter1"] + summary["Encroaching2"]
#             summary["Platter3"] = summary["Platter2"] + summary["Encroaching3"]
            
#             col_order = ["Circle", "Red Call", "Encroaching1", "Platter1","Encroaching2", "Platter2","Encroaching3", "Platter3"]
#             summary = summary[col_order]

#             # Droping the rows where Platter2 is zero
#             summary= summary[summary["Platter2"] != 0]

#             # Sort by Platter1 descending BEFORE adding Total row
#             summary = summary.sort_values("Platter1", ascending=False).reset_index(drop=True)
            
#             totals = summary.select_dtypes(include='number').sum()
#             total_row = pd.DataFrame([totals])
#             total_row["Circle"] = "Total"
#             summary = pd.concat([summary, total_row], ignore_index=True)

            
#             # Convert DataFrame to list of lists
#             data_to_write = [summary.columns.tolist()] + summary.astype(str).values.tolist()
#             worksheet.update(data_to_write)
            
#             show_popup("RAN_CN_DUE report created successfully!", type = "success")
#     except Exception as e:
#         print(f"Error in ran_cn_due_status_platter function : {e}")
#         show_popup(f"Error in RAN_CN_DUE report function : {e}", type = "error")


# def dealerwise_platter(merged_data):
#     try:
#         spreadsheet = connect_gsheet()

#         # To write data in google sheet
#         # Open or create the worksheet
#         try:
#             worksheet = spreadsheet.worksheet("Dealer Platter")
#         except gspread.WorksheetNotFound:
#             worksheet = spreadsheet.add_worksheet("Dealer Platter", rows=5000, cols=30)

#         # Clear existing data and write fresh
#         worksheet.clear()

#         filtered_data = merged_data[
#         (merged_data["status_code"].str.upper().str.strip().isin(["RAN_C_CN_DUE", "RAN_D_CN_DUE"])) |
#         (~merged_data["status_code"].str.upper().str.strip().isin(["RAN_C_CN_DUE", "RAN_D_CN_DUE"]) & 
#         (merged_data["customer_type"].str.lower().str.strip() == "dealer"))
#         ]

#         if not filtered_data.empty:
#             summary = filtered_data.groupby("circle").agg({
#                 "red_call_flag": "sum", "enc1_flag": "sum", "enc2_flag": "sum", "enc3_flag": "sum"
#             }).reset_index()

#             summary = summary.rename(columns={
#                 "circle": "Circle", "red_call_flag": "Red Call",
#                 "enc1_flag": "Encroaching1", "enc2_flag": "Encroaching2", "enc3_flag": "Encroaching3"
#             })

#             summary["Platter1"] = summary["Red Call"] + summary["Encroaching1"]
#             summary["Platter2"] = summary["Platter1"] + summary["Encroaching2"]
#             summary["Platter3"] = summary["Platter2"] + summary["Encroaching3"]
            
#             col_order = ["Circle", "Red Call", "Encroaching1", "Platter1","Encroaching2", "Platter2","Encroaching3", "Platter3"]
#             summary = summary[col_order]
            
#             # Droping the rows where Platter2 is zero
#             summary= summary[summary["Platter2"] != 0]

#             # Sort by Platter1 descending BEFORE adding Total row
#             summary = summary.sort_values("Platter1", ascending=False).reset_index(drop=True)


#             totals = summary.select_dtypes(include='number').sum()
#             total_row = pd.DataFrame([totals])
#             total_row["Circle"] = "Total"
#             summary = pd.concat([summary, total_row], ignore_index=True)
            
#             # Convert DataFrame to list of lists
#             data_to_write = [summary.columns.tolist()] + summary.astype(str).values.tolist()
#             worksheet.update(data_to_write)

#             show_popup("dealerwise_platter report created successfully!", type = "success")
#     except Exception as e:
#         print(f"Error in dealerwise_platter function : {e}")
#         show_popup(f"Error in dealerwise_platter report function : {e}", type = "error")



# def companynamewise_platter(merged_data):
#     try:
#         spreadsheet = connect_gsheet()

#         # 1. Separate non-TBR and TBR records
#         merged_data1 = merged_data[
#             merged_data["status_code"] != "TO_BE_REJECTED"
#         ].copy()

#         tbr_data = merged_data[
#             merged_data["status_code"] == "TO_BE_REJECTED"
#         ].copy()

#         # 2. Group non-TBR records by company and circle
#         summary = (
#             merged_data1.groupby(
#                 ["company_name", "circle"],
#                 dropna=False
#             )
#             .agg({
#                 "red_call_flag": "sum",
#                 "enc1_flag": "sum",
#                 "enc2_flag": "sum",
#                 "enc3_flag": "sum"
#             })
#             .reset_index()
#         )

#         # 3. Rename columns
#         summary = summary.rename(columns={
#             "company_name": "ASP",
#             "circle": "Circle",
#             "red_call_flag": "Red Call",
#             "enc1_flag": "Encroaching1",
#             "enc2_flag": "Encroaching2",
#             "enc3_flag": "Encroaching3"
#         })

#         # 4. Calculate platter values
#         summary["Platter1"] = (
#             summary["Red Call"] + summary["Encroaching1"]
#         )

#         summary["Platter2"] = (
#             summary["Platter1"] + summary["Encroaching2"]
#         )

#         summary["Platter3"] = (
#             summary["Platter2"] + summary["Encroaching3"]
#         )

#         # 5. Define output column order
#         col_order = [
#             "ASP",
#             "Circle",
#             "Red Call",
#             "Encroaching1",
#             "Platter1",
#             "Encroaching2",
#             "Platter2",
#             "Encroaching3",
#             "Platter3"
#         ]

#         summary = summary[col_order]

#         # 6. Sort detailed rows by Red Call descending
#         summary = summary.sort_values(
#             "Red Call",
#             ascending=False
#         ).reset_index(drop=True)

#         # 7. Helper function to generate total rows
#         def create_total_row(data, asp_label):
#             numeric_cols = [
#                 "red_call_flag",
#                 "enc1_flag",
#                 "enc2_flag",
#                 "enc3_flag"
#             ]

#             totals = data[numeric_cols].sum()

#             row = pd.DataFrame([{
#                 "ASP": asp_label,
#                 "Circle": "",
#                 "Red Call": totals["red_call_flag"],
#                 "Encroaching1": totals["enc1_flag"],
#                 "Encroaching2": totals["enc2_flag"],
#                 "Encroaching3": totals["enc3_flag"]
#             }])

#             row["Platter1"] = (
#                 row["Red Call"] + row["Encroaching1"]
#             )

#             row["Platter2"] = (
#                 row["Platter1"] + row["Encroaching2"]
#             )

#             row["Platter3"] = (
#                 row["Platter2"] + row["Encroaching3"]
#             )

#             return row[col_order]

#         # 8. Total excluding TBR
#         total_excl_row = create_total_row(
#             merged_data1,
#             "Total (Excl TBR)"
#         )

#         # 9. TBR total
#         if not tbr_data.empty:
#             tbr_row = create_total_row(
#                 tbr_data,
#                 "TO_BE_REJECTED"
#             )
#         else:
#             tbr_row = pd.DataFrame(columns=col_order)

#         # 10. Grand total including TBR
#         grand_total_row = create_total_row(
#             merged_data,
#             "Grand Total"
#         )

#         # 11. Combine all rows
#         summary = pd.concat(
#             [
#                 summary,
#                 total_excl_row,
#                 tbr_row,
#                 grand_total_row
#             ],
#             ignore_index=True
#         )

#         # 12. Get or create worksheet
#         worksheet_name = "ASP Platter"

#         try:
#             worksheet = spreadsheet.worksheet(worksheet_name)

#         except gspread.WorksheetNotFound:
#             worksheet = spreadsheet.add_worksheet(
#                 title=worksheet_name,
#                 rows=5000,
#                 cols=30
#             )

#         # 13. Clear previous report
#         worksheet.clear()

#         # 14. Prepare data for Google Sheets
#         data_to_write = (
#             [summary.columns.tolist()]
#             + summary.astype(str).values.tolist()
#         )

#         # 15. Upload report
#         worksheet.update(
#             values=data_to_write,
#             range_name="A1",
#             value_input_option="RAW"
#         )

#         show_popup(
#             "Companynamewise platter report created successfully!",
#             type="success"
#         )

#     except Exception as e:
#         print(
#             f"Error in companynamewise platter function: {e}"
#         )

#         show_popup(
#             f"Error creating companynamewise platter report: {e}",
#             type="error"
#         )


# def apply_formatting(workbook, worksheet, summary, title_text):
#     try:
#         # 1. Base Setup & Configuration Measurements
#         num_cols = len(summary.columns)  # Dynamically gets the total number of columns
#         num_rows = len(summary)          # Total number of data rows

#         # Formats
#         fmt_header     = workbook.add_format({'bold': True, 'bg_color': '#FFFF00', 'border': 1, 'align': 'center'})
#         fmt_main_title = workbook.add_format({'bold': True, 'bg_color': '#FFFF00', 'border': 1, 'align': 'center', 'font_size': 14})
#         fmt_red        = workbook.add_format({'bold': True, 'bg_color': "#FF0000", 'border': 1, 'align': 'center'})
#         fmt_orange     = workbook.add_format({'bg_color': "#FFBF00", 'border': 1, 'align': 'center', 'bold': True})
#         fmt_green      = workbook.add_format({'bg_color': "#8BF58B", 'border': 1, 'align': 'center', 'bold': True})
#         fmt_white      = workbook.add_format({'border': 1, 'align': 'center', 'bold': True})
#         fmt_total      = workbook.add_format({'bold': True, 'bg_color': '#1F4E79', 'font_color': '#FFFFFF', 'border': 1, 'align': 'center'})

#         # 2. Write Dynamic Main Title Block
#         report_date = datetime.now().strftime("%d-%b-%Y")
#         worksheet.merge_range(0, 0, 0, num_cols - 1, f"{title_text} --- {report_date}", fmt_main_title)

#         # 3. Write Column Headers Dynamically
#         for col_num, value in enumerate(summary.columns.values):
#             worksheet.write(1, col_num, value, fmt_header)

#         # 4. Iterate and Format Cells Dynamically
#         for row_num in range(2, num_rows + 2):
#             df_row_idx = row_num - 2
            
#             # Check if this row is the summary total marker row
#             status_value = str(summary.iloc[df_row_idx, 0]).upper()
#             is_total = "TOTAL" in status_value

#             for col_num in range(num_cols):
#                 value = summary.iloc[df_row_idx, col_num]

#                 if is_total:
#                     worksheet.write(row_num, col_num, value, fmt_total)
#                 else:
#                     # Fetch the column name for the current iteration and lower-case it
#                     col_name = str(summary.columns[col_num]).lower()
                    
#                     # Apply formatting dynamically based on header text matches
#                     if "red call" in col_name:
#                         fmt = fmt_red
#                     elif "encroaching" in col_name:
#                         fmt = fmt_orange
#                     elif "platter" in col_name:
#                         fmt = fmt_green
#                     else:
#                         fmt = fmt_white  # Default formatting fallback (e.g., for the 'circle' column)
                        
#                     worksheet.write(row_num, col_num, value, fmt)
                    
#         # 5. Dynamically Autoscale and Set All Column Widths
#         worksheet.set_column(0, num_cols - 1, 18)

#     except Exception as e:
#         print(f"Error in Formatting {worksheet} is : {e}")
#         show_popup(f"Error in Formatting {worksheet} is : {e}", type="error")


# def apply_tracker_excel_formatting(workbook, worksheet, df, title_text):
#     try:
#         # --- Formats ---
#         fmt_title   = workbook.add_format({'bold': True, 'bg_color': "#EA98B9", 'border': 1, 'align': 'center', 'font_size': 14})
#         fmt_header  = workbook.add_format({'bold': True, 'bg_color': "#8CB2ED", 'border': 1, 'align': 'center'})
#         fmt_default = workbook.add_format({'bold': True, 'bg_color': "#F2E7DE", 'border': 1, 'align': 'center'})
#         fmt_green   = workbook.add_format({'bg_color': '#8BF58B', 'border': 1, 'align': 'center', 'bold': True})
#         fmt_blue    = workbook.add_format({'bg_color': '#63B3ED', 'border': 1, 'align': 'center', 'bold': True})

#         # Single format for entire Total row
#         fmt_total   = workbook.add_format({'bold': True, 'bg_color': '#1F4E79', 'font_color': '#FFFFFF', 'border': 1, 'align': 'center'})

#         headers  = df.columns.tolist()
#         num_cols = len(headers)
#         total_row_idx = len(df) - 1   # Last row = Total row

#         # --- Merge title row across all columns ---
#         last_col_letter = chr(ord('A') + num_cols - 1)
#         report_date = datetime.now().strftime("%d-%b-%Y")
#         worksheet.merge_range(f'A1:{last_col_letter}1', f"{title_text} --- {report_date}", fmt_title)

#         # --- Write headers in row 2 ---
#         for col_idx, col_name in enumerate(headers):
#             worksheet.write(1, col_idx, col_name, fmt_header)

#         # --- Find P1 and P2 column indices ---
#         p1_cols = [i for i, h in enumerate(headers) if h.endswith("P1")]
#         p2_cols = [i for i, h in enumerate(headers) if h.endswith("P2")]

#         # --- Write data rows with conditional formatting ---
#         for row_idx in range(len(df)):
#             is_total = (row_idx == total_row_idx)   # Check if Total row

#             for col_idx in range(num_cols):
#                 value = df.iloc[row_idx, col_idx]

#                 # Total row → same color for all columns
#                 if is_total:
#                     fmt = fmt_total

#                 elif col_idx in p1_cols:
#                     pair_idx = p1_cols.index(col_idx)
#                     p2_idx   = p2_cols[pair_idx] if pair_idx < len(p2_cols) else None
#                     try:
#                         p1_val = int(float(value))
#                         p2_val = int(float(df.iloc[row_idx, p2_idx])) if p2_idx else 1
#                     except:
#                         p1_val, p2_val = 1, 1

#                     if p1_val == 0 and p2_val == 0:
#                         fmt = fmt_green
#                     elif p1_val == 0:
#                         fmt = fmt_blue
#                     else:
#                         fmt = fmt_default

#                 elif col_idx in p2_cols:
#                     pair_idx = p2_cols.index(col_idx)
#                     p1_idx   = p1_cols[pair_idx] if pair_idx < len(p1_cols) else None
#                     try:
#                         p2_val = int(float(value))
#                         p1_val = int(float(df.iloc[row_idx, p1_idx])) if p1_idx else 1
#                     except:
#                         p1_val, p2_val = 1, 1

#                     if p1_val == 0 and p2_val == 0:
#                         fmt = fmt_green
#                     # elif p1_val == 0:
#                     #     fmt = fmt_blue
#                     else:
#                         fmt = fmt_default

#                 else:
#                     fmt = fmt_default

#                 worksheet.write(row_idx + 2, col_idx, str(value), fmt)

#         # --- Set column widths ---
#         worksheet.set_column(0, 0, 12)
#         worksheet.set_column(1, 1, 15)
#         worksheet.set_column(2, num_cols - 1, 12)

#     except Exception as e:
#         print(f"Error in apply_tracker_excel_formatting: {e}")
#         show_popup(f"Error in tracker Excel formatting: {e}", type="error")

# def fetch_and_format_report():
#     try:
#         spreadsheet = connect_gsheet()
#         output = io.BytesIO()

#         # Regular sheets with standard formatting
#         sheet_configs = [
#             {"sheet": "Daily Circlewise Platter", "title": "All Circlewise Platter And Targets"},
#             {"sheet" : "ASP Platter", "title": "ASP wise Platter Report"},
#             {"sheet": "Statuswise Platter",        "title": "Statuswise Platter And Targets"},
#             {"sheet": "RAN_C_DWC",              "title": "RAN_C_DWC"},
#             {"sheet": "PDNA",                      "title": "PDNA"},
#             {"sheet": "RAN_CN_DUE",                "title": "RAN_C/D_CN_DUE Calls On The Platter And Targets"},
#             {"sheet": "WORK_ALLOCATED","title": "WORK_ALLOCATED Calls On The Platter And Targets"},
#             {"sheet": "Dealer Platter",            "title": "Dealer Circlewise Platter And Targets"},
#             {"sheet": "Circle_Agewise_Report",            "title": "Circle Agewise Platter"},
#         ]

#         with pd.ExcelWriter(output, engine="xlsxwriter") as writer:

#             # --- Standard sheets ---
#             for config in sheet_configs:
#                 sheet_name = config["sheet"]
#                 title_text = config["title"]
#                 try:
#                     ws       = spreadsheet.worksheet(sheet_name)
#                     raw_data = ws.get_all_values()

#                     if not raw_data or len(raw_data) < 2:
#                         print(f"No data found in sheet: {sheet_name}")
#                         continue

#                     df = pd.DataFrame(raw_data[1:], columns=raw_data[0])
#                     print("Columns in dataframe are:", df.columns)
#                     # Convert numeric columns

#                     red_call_cols = [
#                         i for i, col in enumerate(df.columns)
#                         if "red call" in str(col).lower()
#                     ]

#                     if red_call_cols:
#                         red_call_col = red_call_cols[0]
#                         print("Red Call column index:", red_call_col)
#                     else:
#                         print("No column containing 'Red Call' found.")

#                     for col in df.columns[red_call_col:]:
#                         df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0).astype(int)

#                     df.to_excel(writer, sheet_name=sheet_name, index=False, startrow=1)
#                     apply_formatting(writer.book, writer.sheets[sheet_name], df, title_text)
#                     print(f"✅ Sheet written: {sheet_name}")

#                 except gspread.WorksheetNotFound:
#                     print(f"⚠️ Sheet not found, skipping: {sheet_name}")
#                     continue

#             # --- Tracker sheet (special formatting) ---
#             try:
#                 tracker_ws   = spreadsheet.worksheet("Tracker")
#                 tracker_data = tracker_ws.get_all_values()

#                 if tracker_data and len(tracker_data) >= 2:
#                     tracker_df = pd.DataFrame(tracker_data[1:], columns=tracker_data[0])

#                     # 1. Safely check for fixed lead columns (case-insensitive match if needed)
#                     lead_cols = [c for c in ["Date", "Circle"] if c in tracker_df.columns]

#                     # 2. Extract p1, p2, p3 columns dynamically without duplicating code
#                     p_cols = []
#                     for prefix in ["p1", "p2", "p3"]:
#                         cols = [
#                             c
#                             for c in tracker_df.columns
#                             if prefix in c.lower() and c not in lead_cols
#                         ]
#                         p_cols.extend(cols)
#                         print(f"{prefix} columns are:", cols)

#                     # 3. Combine ordered columns while catching remaining uncategorized columns
#                     col_order = lead_cols + p_cols
#                     remaining_cols = [c for c in tracker_df.columns if c not in col_order]
#                     final_order = col_order + remaining_cols

#                     # 4. Reorder and export safely
#                     tracker_df = tracker_df[final_order]
#                     tracker_df.to_excel(
#                         writer, sheet_name="Tracker", index=False, startrow=1
#                     )
#                 # if tracker_data and len(tracker_data) >= 2:
#                 #     tracker_df = pd.DataFrame(tracker_data[1:], columns=tracker_data[0])
#                 #     tracker_df.to_excel(writer, sheet_name="Tracker", index=False, startrow=1)

#                     # ✅ Use special tracker formatting
#                     apply_tracker_excel_formatting(
#                         writer.book,
#                         writer.sheets["Tracker"],
#                         tracker_df,
#                         "Daily Tracker"
#                     )
#                     print("✅ Tracker sheet written")
#                 else:
#                     print("⚠️ No data in Tracker sheet")

#             except gspread.WorksheetNotFound:
#                 print("⚠️ Tracker sheet not found, skipping")

#             # ----- Detailed Raw Data -----
#             try:
#                 raw_ws = spreadsheet.worksheet("Detailed_Data")
#                 raw_data = raw_ws.get_all_values()
                
#                 if raw_data and len(raw_data) >= 2:
#                     raw_df = pd.DataFrame(raw_data[1:], columns=raw_data[0])

#                     raw_df = raw_df[["circle","status_code","service_id", "customer_name","phone1","company_name","provider_phone1","age_reg_days","age_update_days","category"]]

#                     raw_df = raw_df[(raw_df["category"] == "Red Call") | (raw_df["category"] == "Encroaching1") | (raw_df["category"] == "Encroaching2")]

#                     raw_df = raw_df[raw_df["category"].isin(["Red Call", "Encroaching1", "Encroaching2"])]

#                     raw_df["category"] = pd.Categorical(
#                         raw_df["category"],
#                         categories=["Red Call", "Encroaching1", "Encroaching2"],
#                         ordered=True
#                     )

#                     raw_df= raw_df.sort_values("category")

#                     raw_df.to_excel(writer, sheet_name="Raw_Data", index=False)
#                     print("✅ Raw Data sheet written")
#                 else:
#                     print("No raw data found !!")

#             except  gspread.WorksheetNotFound:
#                 print("⚠️ Detailed_Data sheet not found, skipping")

#         show_popup("Platter report ready to download!", type="success")
#         return output.getvalue()

#     except Exception as e:
#         print(f"Error in fetch_and_format_report: {e}")
#         show_popup(f"Error generating report: {e}", type="error")
#         return None


# def send_email(sender_email, app_password, recipient_email, cc_emails, file_bytes):
#     IST = pytz.timezone('Asia/Kolkata')
#     msg = MIMEMultipart()
#     msg['From'] = sender_email

#     # Ensure recipient_email is list
#     if isinstance(recipient_email, str):
#         recipient_email = [recipient_email]

#     if isinstance(cc_emails, str):
#         cc_emails = [cc_emails]

#     # Set headers properly
#     msg['To'] = ", ".join(recipient_email)
#     msg['Cc'] = ", ".join(cc_emails)
#     msg["Subject"] = "Daily Platter Report"

#     # Email body
#     html = "<html><body>Hello, <p>PFA report.</p></body></html>"
#     msg.attach(MIMEText(html, "html"))

#     # 📎 Attachment
#     attachment = MIMEApplication(file_bytes, _subtype="xlsx")
#     attachment.add_header(
#         'Content-Disposition',
#         'attachment',
#         # filename="service_platter_report.xlsx"
#         filename=f"service_platter_report_{datetime.now(IST).strftime('%Y%m%d_%H%M')}.xlsx"
#     )
#     msg.attach(attachment)

#     # Combine all recipients
#     all_recipients = recipient_email + cc_emails

#     try:

#         server = smtplib.SMTP("smtp.gmail.com", 587)
#         server.ehlo()
#         server.starttls()
#         server.ehlo()
#         server.login(sender_email, app_password)
#         print("Login successful...!!!")
#         server.sendmail(sender_email, all_recipients, msg.as_string())

#         print("✅ Email sent with attachment!")

#     except Exception as e:
#         print(f"❌ Error: {e}")

#     finally:
#         try:
#             server.quit()
#         except:
#             pass
            
