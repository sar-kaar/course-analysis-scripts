#pip install xlrd>=2.0.1
import glob
import os
import pandas as pd
import numpy as np
from openpyxl import Workbook, load_workbook
from openpyxl.styles import PatternFill
from openpyxl.utils import get_column_letter
import re

def merge_and_analyze(output_filename="Merged_Result_Analysis.xlsx"):
    """
    Merge all Excel files (.xlsx and .xls) in the current directory into one workbook.
    Each file becomes its own sheet with all original columns.
    Highlights failing students (Course total (Letter) == 'F' or Attendance (Letter) == 'F') with light red background.
    Adds:
    - 'Result Analysis' sheet (summary per subject with total row, unique student count, and Section column)
    - 'Failure Details' sheet (merged Failure Summary and Failure Breakdown with all failure details)
    - 'Enhanced Failure Analysis' sheet (detailed analysis of students who failed courses, with risk levels and sections)
    Logs total files found, processed, and skipped with reasons.
    """
    # Find all Excel files (.xlsx and .xls) in the current directory
    input_files = glob.glob('*.xls*')
    total_files = len(input_files)
    if not input_files:
        print("⚠️ No Excel files found in the current directory.")
        return

    print(f"📁 Found {total_files} Excel files to process.")

    all_failures = {}  # {student: [subjects failed overall]}
    all_grade_only = {}  # {student: [subjects failed grade only]}
    all_att_only = {}  # {student: [subjects failed attendance only]}
    all_both = {}  # {student: [subjects failed both]}
    analysis_rows = []
    enhanced_failure_data = {}  # {student: {course_fails, att_fails, course_totals, att_totals, sections}}
    unique_students = set()  # Track unique students
    serial = 1
    processed_files = 0
    skipped_files = []

    # Function to extract section from subject name
    def extract_section(subject):
        match = re.search(r'([A-Z])$|([A-Z])\-|\-([A-Z])\s', subject)
        if match:
            return next((g for g in match.groups() if g), "Unknown")
        return "Unknown"

    # Create temporary Excel file for pandas to write to
    temp_output = "temp_" + output_filename
    writer = pd.ExcelWriter(temp_output, engine="openpyxl")

    for file_path in input_files:
        file_name = os.path.basename(file_path)
        try:
            # Load Excel file
            df = pd.read_excel(file_path)

            # Check for required columns
            required_columns = {"First name", "Last name", "Attendance (Percentage)", "Attendance (Letter)", 
                                "Course total (Percentage)", "Course total (Letter)"}
            if not required_columns.issubset(df.columns):
                missing_cols = required_columns - set(df.columns)
                print(f"⚠️ Skipping {file_name}: missing required columns {missing_cols}")
                skipped_files.append((file_name, f"Missing columns: {missing_cols}"))
                continue

            # Create temporary 'Student' column for internal use
            df_temp = df.copy()
            df_temp["Student"] = df_temp["First name"].astype(str) + " " + df_temp["Last name"].astype(str)

            # Add unique students to set
            unique_students.update(df_temp["Student"])

            # Clean percentage signs and convert to numeric
            df["Course total (Percentage)"] = df["Course total (Percentage)"].astype(str).str.replace("%", "", regex=False).str.strip()
            df["Attendance (Percentage)"] = df["Attendance (Percentage)"].astype(str).str.replace("%", "", regex=False).str.strip()
            df_temp["Course total (Percentage)"] = pd.to_numeric(df["Course total (Percentage)"], errors="coerce")
            df_temp["Attendance (Percentage)"] = pd.to_numeric(df["Attendance (Percentage)"], errors="coerce")

            # Ensure Letter columns are uppercase and valid
            df["Course total (Letter)"] = df["Course total (Letter)"].str.upper().replace({"": None, "nan": None})
            df["Attendance (Letter)"] = df["Attendance (Letter)"].str.upper().replace({"": None, "nan": None})
            df_temp["Course total (Letter)"] = df["Course total (Letter)"]
            df_temp["Attendance (Letter)"] = df["Attendance (Letter)"]

            # Debug: Print first few rows
            print(f"\nDebug: First few rows of {file_name}:")
            print(df_temp[["Student", "Attendance (Percentage)", "Attendance (Letter)", "Course total (Percentage)", "Course total (Letter)"]].head())

            # Save subject sheet with original columns only
            subject_name = os.path.splitext(file_name)[0][:31]  # Excel sheet name limit
            df.to_excel(writer, sheet_name=subject_name, index=False)

            # Extract section
            section = extract_section(subject_name)

            # Calculate grade counts
            total_students = len(df_temp)
            grade_counts = df_temp["Course total (Letter)"].value_counts().to_dict()
            grade_counts = {
                "A": grade_counts.get("A", 0),
                "B": grade_counts.get("B", 0),
                "C": grade_counts.get("C", 0),
                "D": grade_counts.get("D", 0),
                "F": grade_counts.get("F", 0)
            }

            # Identify failing conditions
            grade_fail = (df_temp["Course total (Letter)"] == "F") & (~df_temp["Course total (Letter)"].isna())
            att_fail = (df_temp["Attendance (Letter)"] == "F") & (~df_temp["Attendance (Letter)"].isna())
            overall_fail = grade_fail | att_fail
            grade_only = grade_fail & ~att_fail
            att_only = att_fail & ~grade_fail
            both_fail = grade_fail & att_fail

            # Get names for each category
            course_fail_names = df_temp[grade_fail]["Student"].tolist()  # Only course failures
            fail_names = df_temp[overall_fail]["Student"].tolist()
            grade_only_names = df_temp[grade_only]["Student"].tolist()
            att_only_names = df_temp[att_only]["Student"].tolist()
            both_names = df_temp[both_fail]["Student"].tolist()

            # Debug output
            print(f"\nProcessing {subject_name}:")
            print(f"Course Only Fails: {grade_only_names}")
            print(f"Attendance Only Fails: {att_only_names}")
            print(f"Both Fails: {both_names}")
            print(f"Overall Fails: {fail_names}")
            print(f"Course Failures (for Failing Students column): {course_fail_names}")

            # Update failure dictionaries
            for name in fail_names:
                if name not in all_failures:
                    all_failures[name] = []
                if subject_name not in all_failures[name]:
                    all_failures[name].append(subject_name)

            for name in grade_only_names:
                if name not in all_grade_only:
                    all_grade_only[name] = []
                if subject_name not in all_grade_only[name]:
                    all_grade_only[name].append(subject_name)

            for name in att_only_names:
                if name not in all_att_only:
                    all_att_only[name] = []
                if subject_name not in all_att_only[name]:
                    all_att_only[name].append(subject_name)

            for name in both_names:
                if name not in all_both:
                    all_both[name] = []
                if subject_name not in all_both[name]:
                    all_both[name].append(subject_name)

            # Update enhanced failure data
            for idx, row in df_temp.iterrows():
                student = row["Student"]
                if student not in enhanced_failure_data:
                    enhanced_failure_data[student] = {
                        "course_fails": [],
                        "att_fails": [],
                        "course_totals": [],
                        "att_totals": [],
                        "sections": set()
                    }
                if row["Course total (Letter)"] == "F" and not pd.isna(row["Course total (Letter)"]):
                    enhanced_failure_data[student]["course_fails"].append(subject_name)
                if row["Attendance (Letter)"] == "F" and not pd.isna(row["Attendance (Letter)"]):
                    enhanced_failure_data[student]["att_fails"].append(subject_name)
                if not pd.isna(row["Course total (Percentage)"]):
                    enhanced_failure_data[student]["course_totals"].append(row["Course total (Percentage)"])
                if not pd.isna(row["Attendance (Percentage)"]):
                    enhanced_failure_data[student]["att_totals"].append(row["Attendance (Percentage)"])
                enhanced_failure_data[student]["sections"].add(section)

            # Collect analysis data
            course_failed_count = grade_counts["F"]
            att_failed_count = len(df_temp[att_fail])
            overall_failed_count = len(df_temp[overall_fail])
            passed_count = total_students - overall_failed_count
            analysis_rows.append({
                "S No": serial,
                "Subject": subject_name,
                "Section": section,
                "Total Students": total_students,
                "A": grade_counts["A"],
                "B": grade_counts["B"],
                "C": grade_counts["C"],
                "D": grade_counts["D"],
                "Course Failed": course_failed_count,
                "Attendance Failed": att_failed_count,
                "Overall Failed": overall_failed_count,
                "Passed Students": passed_count,
                "Class Average (%)": round(df_temp["Course total (Percentage)"].mean(skipna=True), 2) if not df_temp["Course total (Percentage)"].isna().all() else 0,
                "Failing Students": ", ".join(course_fail_names) if course_fail_names else ""
            })
            serial += 1
            processed_files += 1

        except Exception as e:
            print(f"⚠️ Error processing {file_name}: {str(e)}")
            skipped_files.append((file_name, str(e)))
            continue

    # --- Result Analysis sheet ---
    def mark_failures(fail_list):
        if not fail_list:
            return ""
        names = fail_list.split(", ")
        marked = []
        for name in names:
            stripped_name = name.strip()
            if stripped_name and len(all_grade_only.get(stripped_name, []) + all_both.get(stripped_name, [])) > 1:
                marked.append(name + "*")
            else:
                marked.append(name)
        return ", ".join(marked)

    analysis_df = pd.DataFrame(analysis_rows)
    if not analysis_df.empty:
        analysis_df["Failing Students"] = analysis_df["Failing Students"].apply(mark_failures)
        # Add total row
        total_row = {
            "S No": "Total",
            "Subject": "",
            "Section": "",
            "Total Students": len(unique_students),  # Use unique student count
            "A": analysis_df["A"].sum(),
            "B": analysis_df["B"].sum(),
            "C": analysis_df["C"].sum(),
            "D": analysis_df["D"].sum(),
            "Course Failed": analysis_df["Course Failed"].sum(),
            "Attendance Failed": analysis_df["Attendance Failed"].sum(),
            "Overall Failed": analysis_df["Overall Failed"].sum(),
            "Passed Students": len(unique_students) - analysis_df["Overall Failed"].sum(),
            "Class Average (%)": np.average(analysis_df["Class Average (%)"], weights=analysis_df["Total Students"]) if analysis_df["Total Students"].sum() > 0 else 0,
            "Failing Students": ""
        }
        analysis_df = pd.concat([analysis_df, pd.DataFrame([total_row])], ignore_index=True)
        analysis_df.to_excel(writer, sheet_name="Result Analysis", index=False)

    # --- Failure Details sheet ---
    failure_rows = []
    all_students = set(all_failures.keys())
    for student in all_students:
        grade_only_subs = all_grade_only.get(student, [])
        att_only_subs = all_att_only.get(student, [])
        both_subs = all_both.get(student, [])
        subjects_failed = all_failures.get(student, [])
        failure_rows.append({
            "Student": student,
            "Subjects Failed": ", ".join(subjects_failed) if subjects_failed else "",
            "Count": len(subjects_failed),
            "Grade Only Fails": ", ".join(grade_only_subs) if grade_only_subs else "",
            "Attendance Only Fails": ", ".join(att_only_subs) if att_only_subs else "",
            "Both Fails": ", ".join(both_subs) if both_subs else "",
            "Total Failed Subjects": len(set(grade_only_subs + att_only_subs + both_subs))
        })
    failure_df = pd.DataFrame(failure_rows)
    if not failure_df.empty:
        failure_df = failure_df.sort_values(by=["Total Failed Subjects", "Student"], ascending=[False, True])
        failure_df.to_excel(writer, sheet_name="Failure Details", index=False)

    # --- Enhanced Failure Analysis sheet ---
    enhanced_rows = []
    for student, data in enhanced_failure_data.items():
        if data["course_fails"]:  # Only include students with at least one course failure
            course_fails = data["course_fails"]
            att_fails = data["att_fails"]
            course_totals = [x for x in data["course_totals"] if not pd.isna(x)]
            att_totals = [x for x in data["att_totals"] if not pd.isna(x)]
            sections = data["sections"]
            total_course_fails = len(course_fails)
            total_att_fails = len(att_fails)
            # Calculate risk level
            if total_course_fails >= 3 or (total_course_fails + total_att_fails >= 4 and total_course_fails >= 2):
                risk_level = "High"
            elif total_course_fails == 2 or (total_course_fails == 1 and total_att_fails >= 2):
                risk_level = "Medium"
            else:
                risk_level = "Low"
            enhanced_rows.append({
                "Student": student,
                "Total Courses Failed": total_course_fails,
                "Failed Subjects": ", ".join(course_fails) if course_fails else "",
                "Total Attendance Failures": total_att_fails,
                "Subjects with Attendance Failure": ", ".join(att_fails) if att_fails else "",
                "Sections Enrolled": ", ".join(sorted(sections)) if sections else "",
                "Average Course Total (%)": round(np.mean(course_totals), 2) if course_totals else 0,
                "Average Attendance (%)": round(np.mean(att_totals), 2) if att_totals else 0,
                "Risk Level": risk_level
            })
    enhanced_df = pd.DataFrame(enhanced_rows)
    if not enhanced_df.empty:
        enhanced_df = enhanced_df.sort_values(by=["Total Courses Failed", "Total Attendance Failures", "Student"], ascending=[False, False, True])
        enhanced_df.to_excel(writer, sheet_name="Enhanced Failure Analysis", index=False)

    # Close the writer to save the temporary file
    writer.close()

    # Load the workbook for highlighting
    wb = load_workbook(temp_output)
    red_fill = PatternFill(start_color="FFFF9999", end_color="FFFF9999", fill_type="solid")
    yellow_fill = PatternFill(start_color="FFFFFF99", end_color="FFFFFF99", fill_type="solid")
    green_fill = PatternFill(start_color="FF99FF99", end_color="FF99FF99", fill_type="solid")

    # Highlight subject sheets
    for file_path in input_files:
        file_name = os.path.basename(file_path)
        subject_name = os.path.splitext(file_name)[0][:31]
        if subject_name in wb.sheetnames:
            ws = wb[subject_name]
            df = pd.read_excel(temp_output, sheet_name=subject_name)
            if "Course total (Letter)" in df.columns and "Attendance (Letter)" in df.columns:
                for row in range(2, len(df) + 2):  # Start from row 2 (after header)
                    letter = ws[f"{get_column_letter(df.columns.get_loc('Course total (Letter)') + 1)}{row}"].value
                    att_letter = ws[f"{get_column_letter(df.columns.get_loc('Attendance (Letter)') + 1)}{row}"].value
                    if letter == "F" or att_letter == "F":
                        for col in range(1, len(df.columns) + 1):
                            ws[f"{get_column_letter(col)}{row}"].fill = red_fill

    # Highlight Result Analysis sheet
    if "Result Analysis" in wb.sheetnames:
        ws = wb["Result Analysis"]
        df = pd.read_excel(temp_output, sheet_name="Result Analysis")
        for row in range(2, len(df) + 1):  # Up to len(df) to exclude total row
            fail_cell = ws[f"{get_column_letter(df.columns.get_loc('Failing Students') + 1)}{row}"].value
            if fail_cell:
                for col in range(1, len(df.columns) + 1):
                    ws[f"{get_column_letter(col)}{row}"].fill = red_fill

    # Highlight Failure Details sheet
    if "Failure Details" in wb.sheetnames:
        ws = wb["Failure Details"]
        df = pd.read_excel(temp_output, sheet_name="Failure Details")
        for row in range(2, len(df) + 2):
            for col in range(1, len(df.columns) + 1):
                ws[f"{get_column_letter(col)}{row}"].fill = red_fill

    # Highlight Enhanced Failure Analysis sheet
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

    # Summary of processing
    print(f"✅ Processed {processed_files} out of {total_files} files successfully.")
    if skipped_files:
        print(f"❌ Skipped {len(skipped_files)} files:")
        for file_name, reason in skipped_files:
            print(f"  - {file_name}: {reason}")
    print(f"📝 Results saved to {output_filename}")

if __name__ == "__main__":
    merge_and_analyze()