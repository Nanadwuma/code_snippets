import pandas as pd
from datetime import datetime
import streamlit as st

# -------------------------------
# Fixed-Width Field Formatter
# -------------------------------
def format_fixed_width(value, field_type, length, decimal_positions=0, left_justify=False):
    if pd.isna(value) or str(value).strip() == "":
        return " " * length

    s = str(value).replace(",", "")
    if field_type == "numeric":
        try:
            num = float(s)
            num_str = f"{num:.{decimal_positions}f}"

            if left_justify:
                return num_str.ljust(length)[:length]
            else:
                # Truncate from the left if the number is too long
                return num_str[-length:].rjust(length)
        except ValueError:
            return " " * length

    elif field_type == "alphanumeric":
        return s.ljust(length)[:length]

    else:
        raise ValueError(f"Invalid field type: {field_type}")


# -------------------------------
# Column Mapping: (Name, Start, End, Length, Type, [Decimal Pos], [Left Justify])
# Note: Start/End are for documentation; only length matters for output
# -------------------------------
column_mapping = [
    ("Record Type", 0, 1, 1, "alphanumeric"),
    ("Agency Number", 1, 6, 5, "numeric"),
    ("Plan Code", 6, 16, 10, "alphanumeric"),
    ("SSN", 16, 25, 9, "numeric"),
    ("Member Identifier", 25, 34, 9, "numeric"),
    ("First Name", 34, 84, 50, "alphanumeric"),
    ("Middle Name", 84, 134, 50, "alphanumeric"),
    ("Last Name", 134, 184, 50, "alphanumeric"),
    ("Suffix", 184, 194, 10, "alphanumeric"),
    ("Gender", 194, 195, 1, "alphanumeric"),
    ("Date of Birth", 195, 203, 8, "numeric"),
    ("Address Line 1", 203, 253, 50, "alphanumeric"),
    ("Address Line 2", 253, 303, 50, "alphanumeric"),
    ("City", 303, 328, 25, "alphanumeric"),
    ("State", 328, 330, 2, "alphanumeric"),
    ("Zip", 330, 339, 9, "numeric", 0, True),  # left-justified numeric
    ("Out of Country Address", 339, 389, 50, "alphanumeric"),
    ("Job Classification Identifier", 389, 395, 6, "numeric"),
    ("Department Number", 395, 401, 6, "numeric"),
    ("Employment Date", 401, 409, 8, "numeric"),
    ("Date Eligible to Participate in Retirement", 409, 417, 8, "numeric"),
    ("Pay Period begin Date", 417, 425, 8, "numeric"),
    ("Pay Period End Date", 425, 433, 8, "numeric"),
    ("Increase or Decrease in Salary", 433, 434, 1, "alphanumeric"),
    ("Salary", 434, 446, 12, "numeric", 2),
    ("Increase or Decrease in Employee Contributions", 446, 447, 1, "alphanumeric"),
    ("Employee Contributions", 447, 459, 12, "numeric", 2),
    ("Adjustment Code", 459, 469, 10, "alphanumeric"),
    ("Pay Type Code", 469, 479, 10, "alphanumeric"),
    ("Vacation Hours Paid", 479, 484, 5, "numeric", 1),
    ("Contract Period/Employment Period Code", 484, 494, 10, "alphanumeric"),
    ("Retirement Service Period Begin Date", 494, 502, 8, "numeric"),
    ("Retirement Service Period End Date", 502, 510, 8, "numeric"),
    ("Date of Termination", 510, 518, 8, "numeric"),
    ("Termination Reason Type Code", 518, 528, 10, "alphanumeric"),
    ("Shared Position Identifier", 528, 534, 6, "numeric"),
]


# -------------------------------
# Header Record Generator
# -------------------------------
def generate_header(agency_number, report_period, file_creation_date=None):
    if file_creation_date is None:
        file_creation_date = datetime.now().strftime('%Y%m%d')
    header = (
        f"H" +
        agency_number.zfill(5) +
        report_period +
        "001" +  # Format Version
        file_creation_date
    )
    return header.ljust(200)


# -------------------------------
# Trailer Record Generator
# -------------------------------
def generate_trailer(df, agency_number, report_period):
    salary_col = "Salary"
    emp_contrib_col = "Employee Contributions"

    record_count = str(len(df)).zfill(11)

    # Handle numeric conversion safely
    salary_total_raw = pd.to_numeric(df[salary_col], errors="coerce").fillna(0).sum()
    salary_sign = "+" if salary_total_raw >= 0 else "-"
    salary_total = format_fixed_width(abs(salary_total_raw), "numeric", 12, 2)

    contrib_total_raw = pd.to_numeric(df[emp_contrib_col], errors="coerce").fillna(0).sum()
    contrib_sign = "+" if contrib_total_raw >= 0 else "-"
    contrib_total = format_fixed_width(abs(contrib_total_raw), "numeric", 12, 2)

    trailer = (
        f"F" +
        agency_number.zfill(5) +
        report_period +
        record_count +
        salary_sign +
        salary_total +
        contrib_sign +
        contrib_total
    )
    return trailer.ljust(200)  # Pad trailer to 200 chars


# -------------------------------
# Detail Records Generator
# -------------------------------
def generate_detail_records(df):
    formatted_lines = []
    for _, row in df.iterrows():
        line = ""
        for col_info in column_mapping:
            col_name = col_info[0]
            length = col_info[3]
            field_type = col_info[4]
            decimal_positions = col_info[5] if len(col_info) > 5 else 0
            left_justify = col_info[6] if len(col_info) > 6 else False

            value = row.get(col_name, "")
            formatted_value = format_fixed_width(value, field_type, length, decimal_positions, left_justify)
            line += formatted_value
        formatted_lines.append(line)
    return formatted_lines


# -------------------------------
# Main Conversion Function
# -------------------------------
def excel_to_cnt(df, agency_number, report_period, file_creation_date=None):
    header = generate_header(agency_number, report_period, file_creation_date)
    details = generate_detail_records(df)
    trailer = generate_trailer(df, agency_number, report_period)

    # Build content in memory
    output_lines = [header] + details + [trailer]
    return "\n".join(output_lines) + "\n"


# -------------------------------
# Streamlit App UI
# -------------------------------
st.title("ORBIT Excel-to-.CNT Converter")

# File uploader
uploaded_file = st.file_uploader("Upload Excel File", type=["xlsx"])

if uploaded_file:
    try:
        # Load Excel file
        df = pd.read_excel(uploaded_file)

        st.subheader("Preview of Uploaded Data")
        st.dataframe(df.head())

        st.subheader("Header Configuration")
        agency_number = st.text_input("Agency Number", value="37902")
        report_period = st.text_input("Report Period (CCYYMM)", value="202507")
        creation_date = st.text_input("File Creation Date (YYYYMMDD)", value=datetime.today().strftime('%Y%m%d'))

        if st.button("Convert to .CNT"):
            # Validate inputs
            if len(report_period) != 6:
                st.error("Report Period must be in CCYYMM format (6 digits).")
            elif not report_period.isdigit():
                st.error("Report Period must be numeric.")
            elif not agency_number.isdigit() or len(agency_number) > 5:
                st.error("Agency Number must be up to 5 digits.")
            else:
                # Convert
                try:
                    # Generate file content in memory
                    cnt_content = excel_to_cnt(df, agency_number, report_period, creation_date)

                    st.success("File converted successfully!")

                    # Provide downloads
                    st.download_button(
                        label="Download .CNT File",
                        data=cnt_content,
                        file_name=f"ORBIT_{report_period}_{agency_number}.cnt",
                        mime="text/plain"
                    )

                    st.download_button(
                        label="Download Cleaned CSV",
                        data=df.to_csv(index=False),
                        file_name=f"cleaned_data_{report_period}.csv",
                        mime="text/csv"
                    )

                except Exception as e:
                    st.error(f"Error during conversion: {str(e)}")

    except Exception as e:
        st.error(f"Failed to read Excel file: {str(e)}")
