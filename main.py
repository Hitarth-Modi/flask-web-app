import pandas as pd
import openpyxl

mapping_file = "URL_to_Page.xlsx"

# -------------------------------
# LOAD MAPPING
# -------------------------------
mapping_df = pd.read_excel(mapping_file)
mapping_df.columns = mapping_df.columns.str.strip()
url_to_page = dict(zip(mapping_df["URL Pattern"], mapping_df["Page Name"]))

# Sort patterns for smart matching
sorted_patterns = sorted(url_to_page.keys(), key=len, reverse=True)

def get_page_name(url):
    if pd.isna(url):
        return "Other"
    
    url = str(url)

    for pattern in sorted_patterns:
        if pattern in url:
            return url_to_page[pattern]
    
    return "Other"

# -------------------------------
# PROCESS SINGLE USER (KEY CHANGE)
# -------------------------------
def process_single_user(df_user):

    df_user = df_user.copy()

    # ---------------- Journey Pipeline ----------------
    required_columns = ["Event Name", "Time", "cta_name", "Current URL"]

    df_journey = df_user[required_columns].copy()

    valid_events = ["Loaded a Page", "CTA Click", "signup", "Signup Initiated"]
    df_journey["Event Name"] = df_journey["Event Name"].astype(str).str.strip()
    df_journey = df_journey[df_journey["Event Name"].isin(valid_events)]

    df_journey["Time"] = pd.to_datetime(df_journey["Time"], errors="coerce")
    df_journey = df_journey.sort_values(by="Time")

    df_journey["Page Name"] = df_journey["Current URL"].apply(get_page_name)
    df_journey = df_journey[["cta_name", "Page Name"]].fillna("")

    df_clean = df_journey[
        (df_journey.index == 0) |
        (df_journey["cta_name"] != df_journey["cta_name"].shift()) |
        (df_journey["Page Name"] != df_journey["Page Name"].shift())
    ]

    sequence = []
    for i in range(len(df_clean)):
        page = df_clean.iloc[i]["Page Name"]
        cta = df_clean.iloc[i]["cta_name"]

        if page != "":
            sequence.append(page)
        if cta != "":
            sequence.append(cta)

    # ---------------- Summary Pipeline ----------------
    particulars = [
        "Distinct ID", "City", "Country", "UTM Campaign", "UTM Medium",
        "UTM Source", "What describes you best?",
        "Where did you first hear about Gumlet?",
        "Which platform do you use?",
        "Your goal with Gumlet video:",
        "Your goal with Gumlet Image:", "email"
    ]

    details = []

    for col in particulars:
        if col in df_user.columns:
            col_data = df_user[col].dropna()
            col_data = col_data[col_data.astype(str).str.strip() != ""]

            if not col_data.empty:
                details.append(col_data.mode().iloc[0])
            else:
                details.append("")
        else:
            details.append("")

    return details, sequence

# -------------------------------
# MAIN MULTI-USER PROCESS
# -------------------------------
def process_file(input_file):

    df = pd.read_csv(input_file)
    df.columns = df.columns.str.strip()

    if "Distinct ID" not in df.columns:
        raise ValueError("Distinct ID column not found")

    all_details = []
    all_sequences = []
    max_sequence_length = 0

    # 🔥 GROUP BY USER
    grouped = df.groupby("Distinct ID")

    for user_id, df_user in grouped:
        details, sequence = process_single_user(df_user)

        all_details.append(details)
        all_sequences.append(sequence)

        max_sequence_length = max(max_sequence_length, len(sequence))

    return all_details, all_sequences, max_sequence_length

# -------------------------------
# CREATE FINAL EXCEL
# -------------------------------
def create_final_excel(all_details, all_sequences, max_sequence_length):

    particulars = [
        "Distinct ID", "City", "Country", "UTM Campaign", "UTM Medium",
        "UTM Source", "What describes you best?",
        "Where did you first hear about Gumlet?",
        "Which platform do you use?",
        "Your goal with Gumlet video:",
        "Your goal with Gumlet Image:", "email"
    ]

    headers = particulars + [f"Step{i+1}" for i in range(max_sequence_length)]

    wb = openpyxl.Workbook()
    ws = wb.active

    # Headers
    for col_index, header in enumerate(headers, start=1):
        ws.cell(row=1, column=col_index, value=header)

    page_to_url = {v: k for k, v in url_to_page.items()}

    # Rows
    for row_index in range(len(all_details)):
        details = all_details[row_index]
        sequence = all_sequences[row_index]

        full_row = details + sequence + [""] * (max_sequence_length - len(sequence))

        for col_index, value in enumerate(full_row, start=1):
            cell = ws.cell(row=row_index + 2, column=col_index, value=value)

            if col_index > len(details) and value in page_to_url:
                cell.hyperlink = page_to_url[value]
                cell.style = "Hyperlink"

    wb.save("final_combined_output.xlsx")

# -------------------------------
# RUN
# -------------------------------
if __name__ == "__main__":

    input_file = "data_02.csv"

    all_details, all_sequences, max_len = process_file(input_file)

    create_final_excel(all_details, all_sequences, max_len)

    print("🚀 Multi-user final output created successfully")