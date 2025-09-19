import glob
import os
import pandas as pd
import numpy as np
from openpyxl import Workbook, load_workbook
from openpyxl.styles import PatternFill
from openpyxl.utils import get_column_letter
import re

def final_merge(output_filename="Final_Merged_Result_Analysis.xlsx"):
    """
    Merge all *_Merged_Result_Analysis.xlsx files in the current directory into one final workbook.
    Extracts program name from filename (e.g., BBA from BBA_Merged_Result_Analysis.xlsx).
    Combines subject sheets with prefixes (e.g., BBA_).
    Aggregates Result Analysis, Failure Details, and Enhanced Failure Analysis with a 'Program' column.
    Calculates unique student count from all subject sheets.
    Applies highlighting and calculates overall totals.
    """
    # Find all Merged_Result_Analysis.xlsx files in the current directory
    merged_files = glob.glob('*_Merged_Result_Analysis.xlsx')
    if not merged_files:
        print("⚠️ No *_Merged_Result_Analysis.xlsx files found in the current directory.")
        return

    programs = []
    program_files = []
    for file in merged_files:
        program = os.path.basename(file).split('_Merged_Result_Analysis.xlsx')[0]
        programs.append(program)
        program_files.append((program, file))

    print(f"📁 Found {len(program_files)} merged files: {', '.join(programs)}")

    # Create temporary Excel file for pandas to write to
    temp_output = "temp_" + output_filename
    writer = pd.ExcelWriter(temp_output, engine="openpyxl")

    # Collect data for combined sheets
    combined_result_rows = []
    combined_failure_rows = []
    combined_enhanced_rows = []
    unique_students = set()
    all_failures = {}
    serial = 1

    for program, merged_file in program_files:
        try:
            # Load the merged file
            wb = load_workbook(merged_file, data_only=True)
            print(f"\nProcessing {program} merged file...")

            # Collect unique students from subject sheets
            for sheet_name in wb.sheetnames:
                if sheet_name in ['Result Analysis', 'Failure Details', 'Enhanced Failure Analysis']:
                    continue
                df = pd.read_excel(merged_file, sheet_name=sheet_name)
                if 'First name' in df.columns and 'Last name' in df.columns:
                    df['Student'] = df['First name'].astype(str) + ' ' + df['Last name'].astype(str)
                    unique_students.update(df['Student'].str.strip())

            # Copy subject sheets with prefix
            for sheet_name in wb.sheetnames:
                if sheet_name in ['Result Analysis', 'Failure Details', 'Enhanced Failure Analysis']:
                    continue
                new_sheet_name = f"{program}_{sheet_name}"[:31]
                df = pd.read_excel(merged_file, sheet_name=sheet_name)
                df.to_excel(writer, sheet_name=new_sheet_name, index=False)
                print(f"  Copied subject sheet: {sheet_name} -> {new_sheet_name}")

            # Load Result Analysis
            if 'Result Analysis' in wb.sheetnames:
                df_result = pd.read_excel(merged_file, sheet_name='Result Analysis')
                df_result = df_result[df_result['S No'] != 'Total']
                df_result['Program'] = program
                combined_result_rows.extend(df_result.to_dict('records'))
                print(f"  Loaded {len(df_result)} rows from Result Analysis")

            # Load Failure Details
            if 'Failure Details' in wb.sheetnames:
                df_failure = pd.read_excel(merged_file, sheet_name='Failure Details')
                df_failure['Program'] = program
                combined_failure_rows.extend(df_failure.to_dict('records'))
                for _, row in df_failure.iterrows():
                    student = row['Student']
                    subjects = row['Subjects Failed'].split(', ') if row['Subjects Failed'] else []
                    if student not in all_failures:
                        all_failures[student] = []
                    all_failures[student].extend([s.strip() for s in subjects])
                print(f"  Loaded {len(df_failure)} rows from Failure Details")

            # Load Enhanced Failure Analysis
            if 'Enhanced Failure Analysis' in wb.sheetnames:
                df_enhanced = pd.read_excel(merged_file, sheet_name='Enhanced Failure Analysis')
                df_enhanced['Program'] = program
                combined_enhanced_rows.extend(df_enhanced.to_dict('records'))
                print(f"  Loaded {len(df_enhanced)} rows from Enhanced Failure Analysis")

        except Exception as e:
            print(f"⚠️ Error processing {program} merged file: {str(e)}")
            continue

    # --- Combined Result Analysis sheet ---
    if combined_result_rows:
        combined_result_df = pd.DataFrame(combined_result_rows)
        # Mark students failing multiple subjects with *
        def mark_failures(fail_list):
            if pd.isna(fail_list) or fail_list == "":
                return ""
            names = str(fail_list).split(", ")
            marked = []
            for name in names:
                stripped_name = name.strip().rstrip('*')
                if stripped_name and len(all_failures.get(stripped_name, [])) > 1:
                    marked.append(stripped_name + "*")
                else:
                    marked.append(stripped_name)
            return ", ".join(marked)

        combined_result_df['Failing Students'] = combined_result_df['Failing Students'].apply(mark_failures)
        # Add total row
        total_row = {
            "S No": "Total",
            "Subject": "",
            "Section": "",
            "Program": "",
            "Total Students": len(unique_students),
            "A": combined_result_df["A"].sum(),
            "B": combined_result_df["B"].sum(),
            "C": combined_result_df["C"].sum(),
            "D": combined_result_df["D"].sum(),
            "Course Failed": combined_result_df["Course Failed"].sum(),
            "Attendance Failed": combined_result_df["Attendance Failed"].sum(),
            "Overall Failed": combined_result_df["Overall Failed"].sum(),
            "Passed Students": len(unique_students) - combined_result_df["Overall Failed"].sum(),
            "Class Average (%)": np.average(combined_result_df["Class Average (%)"], weights=combined_result_df["Total Students"]) if combined_result_df["Total Students"].sum() > 0 else 0,
            "Failing Students": ""
        }
        combined_result_df = pd.concat([combined_result_df, pd.DataFrame([total_row])], ignore_index=True)
        combined_result_df.to_excel(writer, sheet_name="Result Analysis", index=False)
        print(f"  Combined Result Analysis: {len(combined_result_rows)} rows")

    # --- Combined Failure Details sheet ---
    if combined_failure_rows:
        combined_failure_df = pd.DataFrame(combined_failure_rows)
        if not combined_failure_df.empty:
            combined_failure_df = combined_failure_df.sort_values(by=["Total Failed Subjects", "Student"], ascending=[False, True])
        combined_failure_df.to_excel(writer, sheet_name="Failure Details", index=False)
        print(f"  Combined Failure Details: {len(combined_failure_rows)} rows")

    # --- Combined Enhanced Failure Analysis sheet ---
    if combined_enhanced_rows:
        combined_enhanced_df = pd.DataFrame(combined_enhanced_rows)
        if not combined_enhanced_df.empty:
            combined_enhanced_df = combined_enhanced_df.sort_values(by=["Total Courses Failed", "Total Attendance Failures", "Student"], ascending=[False, False, True])
        combined_enhanced_df.to_excel(writer, sheet_name="Enhanced Failure Analysis", index=False)
        print(f"  Combined Enhanced Failure Analysis: {len(combined_enhanced_rows)} rows")

    # Close the writer
    writer.close()

    # Load the workbook for highlighting
    wb = load_workbook(temp_output)
    red_fill = PatternFill(start_color="FFFF9999", end_color="FFFF9999", fill_type="solid")
    yellow_fill = PatternFill(start_color="FFFFFF99", end_color="FFFFFF99", fill_type="solid")
    green_fill = PatternFill(start_color="FF99FF99", end_color="FF99FF99", fill_type="solid")

    # Highlight subject sheets
    for sheet_name in wb.sheetnames:
        if sheet_name in ['Result Analysis', 'Failure Details', 'Enhanced Failure Analysis']:
            continue
        ws = wb[sheet_name]
        df = pd.read_excel(temp_output, sheet_name=sheet_name)
        if 'Course total (Letter)' in df.columns and 'Attendance (Letter)' in df.columns:
            for row in range(2, len(df) + 2):
                letter = ws[f"{get_column_letter(df.columns.get_loc('Course total (Letter)') + 1)}{row}"].value
                att_letter = ws[f"{get_column_letter(df.columns.get_loc('Attendance (Letter)') + 1)}{row}"].value
                if letter == 'F' or att_letter == 'F':
                    for col in range(1, len(df.columns) + 1):
                        ws[f"{get_column_letter(col)}{row}"].fill = red_fill

    # Highlight Result Analysis
    if "Result Analysis" in wb.sheetnames:
        ws = wb["Result Analysis"]
        df = pd.read_excel(temp_output, sheet_name="Result Analysis")
        for row in range(2, len(df) + 1):
            if row > len(df) - 1:
                break
            fail_cell = ws[f"{get_column_letter(df.columns.get_loc('Failing Students') + 1)}{row}"].value
            if fail_cell:
                for col in range(1, len(df.columns) + 1):
                    ws[f"{get_column_letter(col)}{row}"].fill = red_fill

    # Highlight Failure Details
    if "Failure Details" in wb.sheetnames:
        ws = wb["Failure Details"]
        df = pd.read_excel(temp_output, sheet_name="Failure Details")
        for row in range(2, len(df) + 2):
            for col in range(1, len(df.columns) + 1):
                ws[f"{get_column_letter(col)}{row}"].fill = red_fill

    # Highlight Enhanced Failure Analysis
    if "Enhanced Failure Analysis" in wb.sheetnames:
        ws = wb["Enhanced Failure Analysis"]
        df = pd.read_excel(temp_output, sheet_name="Enhanced Failure Analysis")
        for row in range(2, len(df) + 2):
            risk_level = ws[f"{get_column_letter(df.columns.get_loc('Risk Level') + 1)}{row}"].value
            fill = red_fill if risk_level == "High" else yellow_fill if risk_level == "Medium" else green_fill
            for col in range(1, len(df.columns) + 1):
                ws[f"{get_column_letter(col)}{row}"].fill = fill

    # Save the final workbook
    wb.save(output_filename)
    os.remove(temp_output)

    print(f"✅ Final merge completed. Results saved to {output_filename}")

if __name__ == "__main__":
    final_merge()