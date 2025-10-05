import pandas as pd
import sys
import customtkinter
from tkinter import filedialog, messagebox
from tkinter import *
import tkinter
from datetime import datetime
import re
import json
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Alignment
import win32com.client as win32
from datetime import datetime, timedelta
import os
import json


email_file = "email_data.json"

# Default email lists
default_email_data = {
    "receiver_email": [
        "hany.ali.binday@huawei.com",
        "mohamed.husain@huawei-partners.com",
        "thomas.gameel.fakhry1@huawei-partners.com",
        "mohamed.elanwr.ext@orange.com",
        "mmzekry.ext@orange.com"
    ],
    "cc_email": [
        "chendi57@huawei-partners.com",
        "zhangrunze6@huawei-partners.com",
        "liuxiangfeng5@h-partners.com",
        "eslam.amged.taha@huawei-partners.com"
    ]
}

# Ensure the email file exists and contains valid data
if not os.path.exists(email_file):
    with open(email_file, "w") as file:
        json.dump(default_email_data, file)

# Load email data
with open(email_file, "r") as file:
    email_data = json.load(file)


# Functions for editing email lists
def edit_emails(email_type):
    def save_emails():
        updated_emails = email_text.get("1.0", "end").strip().split("\n")
        email_data[email_type] = updated_emails
        with open(email_file, "w") as file:
            json.dump(email_data, file)
        edit_window.destroy()

    edit_window = customtkinter.CTkToplevel(root)
    edit_window.title(f"Edit {email_type.replace('_', ' ').title()}")
    edit_window.geometry("400x300")

    email_label = customtkinter.CTkLabel(edit_window, text=f"Edit {email_type.replace('_', ' ').title()}:", font=("Roboto", 14, "bold"))
    email_label.pack(pady=10)

    email_text = customtkinter.CTkTextbox(edit_window, width=350, height=200)
    email_text.pack(pady=10)
    email_text.insert("1.0", "\n".join(email_data[email_type]))

    save_button = customtkinter.CTkButton(edit_window, text="Save", command=save_emails, hover_color="green", font=("Roboto", 12, "bold"))
    save_button.pack(pady=10)



def calculate_precentage(Incident_ticket_df, alarm_df):

    incident_columns = [
        "Source ticket ID(Create TT)",
        "Ticket ID",
        "Parent OrderId",
        "Title",
        "Vendor(Create TT_vendor)",
        "Is VIP",
        "Grouping Resend Flag(Create TT_grouping_resend_flag)",
    ]
    Incident_ticket_df = Incident_ticket_df[incident_columns]
    Incident_ticket_df = Incident_ticket_df.rename(
        columns={
            "Source ticket ID(Create TT)": "HP Ticket ID",
            "Vendor(Create TT_vendor)": "vendor",
            "Grouping Resend Flag(Create TT_grouping_resend_flag)": "resend_flag",
        }
    )

    audit_columns = ["Group Ticket ID", "Ticket ID"]
    alarm_df = alarm_df[audit_columns]

    df_Grouping_Ticket = Incident_ticket_df[
        Incident_ticket_df["Title"].str.contains(
            "Multiple Site down", case=False, na=False
        )
    ]

    df_Single_ticket = Incident_ticket_df[Incident_ticket_df["Parent OrderId"].isna()]
    Incident_ticket_df['resend_flag'] = Incident_ticket_df['resend_flag'].astype(str)
    df_Resending = Incident_ticket_df[
        Incident_ticket_df["resend_flag"].str.contains("Yes", case=False, na=False)
    ]

    df_Single_ticket["vendor"] = df_Single_ticket.apply(
        lambda row: (
            "Nokia"
            if pd.isna(row["vendor"]) and "Nokia" in row["Title"]
            else ("Huawei" if pd.isna(row["vendor"]) else row["vendor"])
        ),
        axis=1,
    )

    if not df_Resending.empty:
        df_Resending["vendor"] = df_Resending.apply(
            lambda row: (
                "Nokia"
                if pd.isna(row["vendor"]) and "Nokia" in row["Title"]
                else ("Huawei" if pd.isna(row["vendor"]) else row["vendor"])
            ),
            axis=1,
        )

    df_Single_ticket = df_Single_ticket.merge(
        alarm_df[["Ticket ID", "Group Ticket ID"]], how="left", on="Ticket ID"
    )

    filtered_df_Single_ticket = df_Single_ticket[
        df_Single_ticket["Group Ticket ID"].isna()
        | (df_Single_ticket["Is VIP"] != "Yes")
    ]

    final_df = pd.concat(
        [filtered_df_Single_ticket, df_Resending, df_Grouping_Ticket], ignore_index=True
    )

    final_df["HP Ticket ID"] = final_df["HP Ticket ID"].fillna("")

    # Pivot table for OWS Tickets (count of Ticket ID)

    final_df["vendor"] = final_df["vendor"].str.strip().str.upper()

    # Replace specific variations of vendor names
    final_df["vendor"] = final_df["vendor"].replace(
        {"HUAWEI": "Huawei", "NOKIA": "Nokia"}
    )

    final_df.drop_duplicates(subset=["Ticket ID"], inplace=True)

    ows_tickets = final_df.groupby("vendor")["Ticket ID"].count().reset_index()
    ows_tickets.rename(columns={"Ticket ID": "OWS Tickets"}, inplace=True)

    # Pivot table for HP Tickets (count of HP Ticket ID)
    hp_tickets = (
        final_df.groupby("vendor")["HP Ticket ID"]
        .apply(lambda x: x[x != ""].count())
        .reset_index()
    )
    hp_tickets.rename(columns={"HP Ticket ID": "HP Tickets"}, inplace=True)

    # Merge the two tables
    summary_table = pd.merge(ows_tickets, hp_tickets, on="vendor", how="outer")

    # Calculate percentage (HP Tickets / OWS Tickets)
    summary_table["Percentage"] = (
        summary_table["HP Tickets"] / summary_table["OWS Tickets"] * 100
    ).round(2)

    # Add total row
    total_row = {
        "vendor": "All",
        "OWS Tickets": summary_table["OWS Tickets"].sum(),
        "HP Tickets": summary_table["HP Tickets"].sum(),
        "Percentage": (
            summary_table["HP Tickets"].sum() / summary_table["OWS Tickets"].sum() * 100
        ).round(2),
    }
    summary_table = pd.concat(
        [summary_table, pd.DataFrame([total_row])], ignore_index=True
    )

    final_df.drop(columns=["Parent OrderId", "Group Ticket ID"], inplace=True)

    return final_df, summary_table


def Extract_FM_SDM_Sync_issues(df_tickets, df_alarms):
    issue_columns = ["Ticket ID", "HP Ticket ID", "Ticket_Type", "Issue_Name", "vendor"]
    
    # df_alarms = df_alarms[~df_alarms['Alarm Name'].isin(["S1ap Link Down","Nokia 4G Site Down – RAN"])]
    
    
    incident_columns = [
        "Source ticket ID(Create TT)",
        "Ticket ID",
        "Fault Recovery Time(Process TT)",
        "Vendor(Create TT_vendor)",
        "EMS Alarm No.(Create TT_emsalarmno)",
    ]
    df_tickets = df_tickets[incident_columns]
    df_tickets = df_tickets.rename(
        columns={
            "Source ticket ID(Create TT)": "HP Ticket ID",
            "Vendor(Create TT_vendor)": "vendor",
        }
    )

    df_tickets["EMS Alarm No.(Create TT_emsalarmno)"] = df_tickets[
        "EMS Alarm No.(Create TT_emsalarmno)"
    ].astype(str)

    audit_columns = ["Alarm Name","Alarm SN", "Ticket ID", "Cleared On"]
    df_alarms = df_alarms[audit_columns]
    df_alarms["Alarm SN"] = df_alarms["Alarm SN"].astype(str)

    ####  work on FM TO SDM

    
    df_alarms_copy = df_alarms.copy()
    df_tickets_copy = df_tickets.copy()

    df_alarms_copy.dropna(subset=["Ticket ID", "Cleared On"], inplace=True)

    merged_df_1 = df_alarms_copy.merge(df_tickets_copy, how="inner", on="Ticket ID")
    FM_to_SDM_Sync_issue_df = merged_df_1[
        merged_df_1["Fault Recovery Time(Process TT)"].isnull()
    ]

    FM_to_SDM_Sync_issue_df = FM_to_SDM_Sync_issue_df.assign(
        Ticket_Type="Single", Issue_Name="FM to SDM Sync"
    )
    FM_to_SDM_Sync_issue_df = FM_to_SDM_Sync_issue_df[issue_columns]

    ##### sdm to fm sync issue
    df_alarms_copy = df_alarms.copy()
    df_tickets_copy = df_tickets.copy()
    print(df_alarms_copy.columns)
    df_alarms_copy = df_alarms_copy[df_alarms_copy['Alarm Name']!="S1ap Link Down"]
    df_tickets_copy.dropna(subset=["EMS Alarm No.(Create TT_emsalarmno)"], inplace=True)
    


    merged_df_2 = df_tickets_copy.merge(
        df_alarms_copy,
        how="inner",
        left_on="EMS Alarm No.(Create TT_emsalarmno)",
        right_on="Alarm SN",
    )
    
    merged_df_2.to_excel("merged_df_2.xlsx", index=False)
    SDM_to_FM_Sync_issue_df = merged_df_2[merged_df_2["Ticket ID_y"].isnull()]

    SDM_to_FM_Sync_issue_df = SDM_to_FM_Sync_issue_df.assign(
        Ticket_Type="Single", Issue_Name="SDM to FM Sync"
    )

    issue_columns = [
        "Ticket ID_x",
        "HP Ticket ID",
        "Ticket_Type",
        "Issue_Name",
        "vendor",
    ]
    SDM_to_FM_Sync_issue_df = SDM_to_FM_Sync_issue_df[issue_columns]
    SDM_to_FM_Sync_issue_df = SDM_to_FM_Sync_issue_df.rename(
        columns={"Ticket ID_x": "Ticket ID"}
    )
    return pd.concat(
        [FM_to_SDM_Sync_issue_df, SDM_to_FM_Sync_issue_df], ignore_index=True
    )


def Extract_Disk_IO_issues(df_tickets, df_alarms):
    issue_columns = ["Ticket ID", "HP Ticket ID", "Ticket_Type", "Issue_Name", "vendor"]
    incident_columns = [
        "Source ticket ID(Create TT)",
        "Ticket ID",
        "Vendor(Create TT_vendor)",
        "Parent OrderId",
    ]
    df_tickets = df_tickets[incident_columns]
    df_tickets = df_tickets.rename(
        columns={
            "Source ticket ID(Create TT)": "HP Ticket ID",
            "Vendor(Create TT_vendor)": "vendor",
        }
    )

    audit_columns = ["Ticket ID", "Group Ticket ID"]
    df_alarms = df_alarms[audit_columns]

    df_tickets_copy = df_tickets.copy()

    df_tickets = df_tickets[~df_tickets["Parent OrderId"].isna()]
    merged_df = df_tickets.merge(df_alarms, how="inner", on="Ticket ID")

    merged_df = merged_df[merged_df["Group Ticket ID"].isna()]

    merged_df = merged_df.drop_duplicates(subset=["Parent OrderId"])

    Disk_IO_issues = df_tickets_copy[
        df_tickets_copy["Ticket ID"].isin(merged_df["Parent OrderId"])
    ]

    Disk_IO_issues = Disk_IO_issues.assign(
        Ticket_Type="Grouping", Issue_Name="Disk IO 100%"
    )

    Disk_IO_issues = Disk_IO_issues[issue_columns]

    return Disk_IO_issues


def extract_alarm_source(title):
    match = re.search(r":(.*?):", title)
    if match:
        return match.group(1)
    else:
        return None


def Extract_cmdb_missing_data(df_tickets):
    issue_columns = ["Ticket ID", "HP Ticket ID", "Ticket_Type", "Issue_Name", "vendor"]
    incident_columns = [
        "Source ticket ID(Create TT)",
        "Ticket ID",
        "Vendor(Create TT_vendor)",
        "Title",
        "Device Name(Create TT)",
        "Cell Number(Create TT_cell_number)",
    ]
    df_tickets = df_tickets[incident_columns]
    df_tickets = df_tickets.rename(
        columns={
            "Source ticket ID(Create TT)": "HP Ticket ID",
            "Vendor(Create TT_vendor)": "vendor",
        }
    )

    issue_cmdb_missing_data = df_tickets[
        (~df_tickets["Title"].str.contains("Multiple Site"))
        & (df_tickets["Device Name(Create TT)"].isna())
    ]

    issue_cmdb_missing_data["Alarm Source"] = issue_cmdb_missing_data["Title"].apply(
        extract_alarm_source
    )
    issue_cmdb_missing_data["Issue_Name"] = "CMDB Missing Data"
    issue_cmdb_missing_data["Ticket_Type"] = "Single"

    issue_cmdb_missing_data["vendor"] = issue_cmdb_missing_data.apply(
        lambda row: (
            "Nokia"
            if pd.isna(row["vendor"]) and "Nokia" in row["Title"]
            else ("Huawei" if pd.isna(row["vendor"]) else row["vendor"])
        ),
        axis=1,
    )
    selected_columns = ["Ticket ID", "HP Ticket ID", "Alarm Source", "vendor"]

    return (
        issue_cmdb_missing_data[selected_columns],
        issue_cmdb_missing_data[issue_columns],
    )


def Extract_Zero_Cell_issues(df_tickets):
    issue_columns = ["Ticket ID", "HP Ticket ID", "Ticket_Type", "Issue_Name", "vendor"]
    incident_columns = [
        "Source ticket ID(Create TT)",
        "Ticket ID",
        "Vendor(Create TT_vendor)",
        "Title",
        "Device Name(Create TT)",
        "Cell Number(Create TT_cell_number)",
    ]
    df_tickets = df_tickets[incident_columns]
    df_tickets = df_tickets.rename(
        columns={
            "Source ticket ID(Create TT)": "HP Ticket ID",
            "Vendor(Create TT_vendor)": "vendor",
        }
    )

    df_tickets = df_tickets[
        (df_tickets["Cell Number(Create TT_cell_number)"] == 0)
        | (df_tickets["Cell Number(Create TT_cell_number)"].isna())
    ]
    df_tickets = df_tickets[~df_tickets["Device Name(Create TT)"].isna()]

    Zero_Cells_issues = df_tickets.assign(Issue_Name="Zero Cells")
    Zero_Cells_issues["Ticket_Type"] = Zero_Cells_issues["Title"].apply(
        lambda x: (
            "grouping"
            if pd.notna(x) and "Multiple Site down" in x.lower()
            else "Single"
        )
    )

    selected_columns = ["Ticket ID", "HP Ticket ID", "vendor", "Device Name(Create TT)"]
    return Zero_Cells_issues[selected_columns], Zero_Cells_issues[issue_columns]


def Extract_Running_Tickets_on_HP_but_closed_on_OWS(df_Running_tickets, df_Running_export):
    issue_columns = ["Ticket ID", "HP Ticket ID", "Ticket_Type", "Issue_Name", "vendor"]
    incident_columns = [
        "Source ticket ID(Create TT)",
        "Ticket ID",
        "Vendor(Create TT_vendor)",
        "Title",
        "Fault Recovery Time(Process TT)",
    ]
    df_Running_tickets = df_Running_tickets[incident_columns]
    df_Running_tickets = df_Running_tickets.rename(
        columns={
            "Source ticket ID(Create TT)": "HP Ticket ID",
            "Vendor(Create TT_vendor)": "vendor",
        }
    )

    merged_df = df_Running_export.merge(
        df_Running_tickets, how="inner", left_on="Autin ID", right_on="Ticket ID"
    )

    Ticket_closed_on_OWS_but_running_on_HP = merged_df[~merged_df["Fault Recovery Time(Process TT)"].isnull()]

    if Ticket_closed_on_OWS_but_running_on_HP.empty:
        print("No tickets found with 'Fault Recovery Time(Process TT)'")
        empty_df_1 = pd.DataFrame(columns=["Ticket ID", "HP Ticket ID", "Fault Recovery Time(Process TT)", "vendor"])
        empty_df_2 = pd.DataFrame(columns=issue_columns)
        return empty_df_1, empty_df_2

    Ticket_closed_on_OWS_but_running_on_HP["Ticket_Type"] = Ticket_closed_on_OWS_but_running_on_HP["Title"].apply(
        lambda x: ("grouping" if pd.notna(x) and "Multiple Site down" in x.lower() else "Single")
    )

    Ticket_closed_on_OWS_but_running_on_HP["vendor"] = (
        Ticket_closed_on_OWS_but_running_on_HP.apply(
            lambda row: (
                "Nokia" if pd.isna(row["vendor"]) and "Nokia" in row["Title"]
                else ("Huawei" if pd.isna(row["vendor"]) else row["vendor"])
            ),
            axis=1,
        )
    )
    print(Ticket_closed_on_OWS_but_running_on_HP.columns)
    Ticket_closed_on_OWS_but_running_on_HP["HP Ticket ID"] = Ticket_closed_on_OWS_but_running_on_HP["Number"]
    Ticket_closed_on_OWS_but_running_on_HP["Issue_Name"] = "Running on HP but closed on OWS"

    selected_columns = [
        "Ticket ID",
        "HP Ticket ID",
        "Fault Recovery Time(Process TT)",
        "vendor",
    ]

    return Ticket_closed_on_OWS_but_running_on_HP[selected_columns], Ticket_closed_on_OWS_but_running_on_HP[issue_columns]



def Extract_Not_Sent_Sites_to_HP(OWS_to_HP_data):
    issue_columns = ["Ticket ID", "HP Ticket ID", "Ticket_Type", "Issue_Name", "vendor"]

    Not_Sent_Sites_to_HP_Issues = OWS_to_HP_data[
        (OWS_to_HP_data["HP Ticket ID"].isna()) | (OWS_to_HP_data["HP Ticket ID"] == "")
    ]
    # print(Not_Sent_Sites_to_HP_Issues)

    # Not_Sent_Sites_to_HP_Issues.to_csv("Not_Sent_Sites_to_HP_Issues.csv", index=False)
    Not_Sent_Sites_to_HP_Issues["Ticket_Type"] = Not_Sent_Sites_to_HP_Issues[
        "Title"
    ].apply(
        lambda x: (
            "grouping"
            if pd.notna(x) and "Multiple Site down" in x.lower()
            else "Single"
        )
    )

    Not_Sent_Sites_to_HP_Issues["Issue_Name"] = Not_Sent_Sites_to_HP_Issues[
        "Ticket_Type"
    ].apply(
        lambda x: (
            "Not Sent Sites to HP (Single)"
            if x == "Single"
            else "Not Sent Sites to HP (Grouping)"
        )
    )

    return Not_Sent_Sites_to_HP_Issues[issue_columns]


def Extract_OWS_HP_TICKET_CRAETED(df_alarms):
    issue_columns = ["Ticket ID", "HP Ticket ID", "Ticket_Type", "Issue_Name", "vendor"]
    selected_columns = [
        "Alarm Reporting Type",
        "Alarm Name",
        "Raw Alarm Name",
        "Alarm SN",
        "Alarm Coding ID",
        "Alarm Source",
        "Site ID",
        "Location",
        "FM Office",
        "Network Type",
        "Vendor",
        "WE VIP",
        "VIP",
        "Hub",
        "First Occurred On",
        "Cleared On",
        "Duration(hh:mm:ss)",
        "DC Rule Result",
        "Ticket Suppression Rule Result",
        "Ticket ID",
        "Ticket Creation Failure Cause",
    ]
    df_alarms = df_alarms[selected_columns]

    alarm_names_list = [
        'CSL Fault', 'OML Fault', 'NodeB Unavailable', 
        'Huawei 4G Site Down', 'Nokia 2G Site Down', 
        'Nokia 3G Site Down', 'Nokia 4G Site Down'
    ]

    df_alarms = df_alarms[df_alarms['Alarm Name'].isin(alarm_names_list)]
    
    df_alarms["Duration(hh:mm:ss)"] = pd.to_timedelta(df_alarms["Duration(hh:mm:ss)"])

    # df_alarms.to_csv("OWS_HP_TICKET_CRAETED.csv", index=False)

    # Filter rows where duration is greater than '00:25:00'
    Duration_filtered_df = df_alarms[
        df_alarms["Duration(hh:mm:ss)"] > pd.Timedelta("00:25:00")
    ]

    Duration_filtered_df = Duration_filtered_df[
        Duration_filtered_df["Ticket Suppression Rule Result"] != "Suppressed"
    ]

    Duration_filtered_df = Duration_filtered_df[
        Duration_filtered_df["Alarm Reporting Type"] == "Real Time"
    ]

    Duration_filtered_df = Duration_filtered_df[
        Duration_filtered_df["DC Rule Result"] != "DC C"
    ]

    Duration_filtered_df = Duration_filtered_df[
        Duration_filtered_df["Ticket ID"].isna()
    ]

    Duration_filtered_df = Duration_filtered_df[
        ~Duration_filtered_df["Ticket Creation Failure Cause"].str.contains(
            "Suppression", case=False, na=False
        )
    ]

    Duration_filtered_df["Vendor"] = Duration_filtered_df["Vendor"].replace(
        "NetAct", "Nokia"
    )

    NO_OWS_HP_TICKET_CRAETED_DATA = Duration_filtered_df
    NO_OWS_HP_TICKET_CRAETED_DATA["Vendor"] = NO_OWS_HP_TICKET_CRAETED_DATA.apply(
        lambda row: (
            "Nokia"
            if row["Vendor"] == "MCP_Virtual_Vendor" and "Nokia" in row["Alarm Name"]
            else ("HUAWEI" if row["Vendor"] == "MCP_Virtual_Vendor" else row["Vendor"])
        ),
        axis=1,
    )
    NO_OWS_HP_TICKET_CRAETED_Issues = pd.DataFrame(columns=issue_columns)

    NO_OWS_HP_TICKET_CRAETED_Issues["Ticket ID"] = NO_OWS_HP_TICKET_CRAETED_DATA[
        "Alarm SN"
    ]
    NO_OWS_HP_TICKET_CRAETED_Issues["Ticket_Type"] = "Single"
    NO_OWS_HP_TICKET_CRAETED_Issues["Issue_Name"] = "OWS HP Ticket not created"
    NO_OWS_HP_TICKET_CRAETED_Issues["vendor"] = NO_OWS_HP_TICKET_CRAETED_DATA["Vendor"]
    NO_OWS_HP_TICKET_CRAETED_Issues["HP Ticket ID"] = ""

    return NO_OWS_HP_TICKET_CRAETED_DATA, NO_OWS_HP_TICKET_CRAETED_Issues


def send_mail(ows_to_hp_report, issues_pivot_table, output_dir, today_date):
    # Convert dataframes to HTML
    ows_to_hp_report = ows_to_hp_report.to_html(index=False, classes="table table-bordered")
    issues_pivot_table = issues_pivot_table.to_html(index=True, na_rep="", classes="table table-bordered")

    # Format HTML tables
    ows_to_hp_report = f"""
        <style>
            .table {{
                width: 100%;
                border-collapse: collapse;
            }}
            .table th, .table td {{
                border: 1px solid black;
                padding: 8px;
                text-align: center;
            }}
        </style>
        {ows_to_hp_report}
    """

    issues_pivot_table = f"""
        <style>
            .table {{
                width: 100%;
                border-collapse: collapse;
            }}
            .table th, .table td {{
                border: 1px solid black;
                padding: 8px;
                text-align: center;
            }}
        </style>
        {issues_pivot_table}
    """

    # Construct the email body
    email_body = f"""
        <html>
        <head>
        <style>
            table {{
                border-collapse: collapse;
                width: 100%;
            }}
            th, td {{
                border: 1px solid #dddddd;
                text-align: left;
                padding: 8px;
            }}
            th {{
                background-color: #f2f2f2;
            }}
            .signature {{
                font-style: italic;
            }}
        </style>
        </head>
        <body>
        <p>Dears,</p>
        <p> •Yesterday Percentage</p>
        {ows_to_hp_report}
        <p> •Issue List </p>
        {issues_pivot_table}
        </body>
        </html>
    """

    # File attachments
    attachment_filename = f"HP Audit Tool Report {today_date}.xlsx"
    attachment_path = os.path.join(output_dir, attachment_filename)
    attachment_filename2 = "Running Tickets closed on OWS but running on HP data.csv"
    attachment_path2 = os.path.join(output_dir, attachment_filename2)

    # Load email addresses from the JSON file
    receiver_email = email_data.get("receiver_email", [])
    cc_email = email_data.get("cc_email", [])

    # Setup and send the email
    outlook = win32.Dispatch("outlook.application")
    mail = outlook.CreateItem(0)
    mail.To = ";".join(receiver_email)
    mail.CC = ";".join(cc_email)
    mail.Subject = "HP Integration QC"
    mail.HTMLBody = email_body
    mail.Attachments.Add(attachment_path)
    mail.Attachments.Add(attachment_path2)

    mail.Display()  # Display the email before sending for review


def Extract_Synthetic_clearance_issues(df_alarms):

    issue_columns = ["Ticket ID", "HP Ticket ID", "Ticket_Type", "Issue_Name", "vendor"]
    selected_columns = [
        "Alarm Reporting Type",
        "Alarm Name",
        "Raw Alarm Name",
        "Alarm SN",
        "Alarm Coding ID",
        "Alarm Source",
        "Site ID",
        "Location",
        "FM Office",
        "Network Type",
        "Vendor",
        "WE VIP",
        "VIP",
        "Hub",
        "First Occurred On",
        "Cleared On",
        "Duration(hh:mm:ss)",
        'Synthetic Rule Group ID',
        'Synthetic Rule Result'
    ]
    df_alarms  = df_alarms[selected_columns]
    df_alarms  = df_alarms[~df_alarms["Synthetic Rule Result"].str.contains("normal", case=False, na=False)]

    df_parents = df_alarms[['Synthetic Rule Group ID','Synthetic Rule Result','Cleared On']]
    df_parents = df_parents[df_parents['Synthetic Rule Result'].str.contains('Synthetic P', case=False, na=False)]
    df_parents = df_parents.drop_duplicates(subset=['Synthetic Rule Group ID'])
    df_parents.rename(columns={'Cleared On':'cleared on Parents'}, inplace=True)

    df_childs  = df_alarms[['Synthetic Rule Group ID','Synthetic Rule Result','Cleared On']]
    df_childs  = df_childs[df_childs['Synthetic Rule Result'].str.contains('Synthetic C', case=False, na=False)]
    df_childs.rename(columns={'Cleared On':'cleared on Childs'}, inplace=True)

    merged_df = df_parents.merge(df_childs, on='Synthetic Rule Group ID', how='inner')

    # merged_df.to_csv("Synthetic_clearance_data_parents_childs.csv", index=False)

    # Step 6: Identify groups where:
    # - All 'cleared on Childs' are non-null
    # - 'cleared on Parents' is null
    result_df = merged_df.groupby('Synthetic Rule Group ID').filter(
        lambda group: group['cleared on Childs'].notna().all() and group['cleared on Parents'].isna().all()
    )

    Synthetic_clearance_data = df_alarms[
        (df_alarms['Synthetic Rule Group ID'].isin(result_df['Synthetic Rule Group ID'])) &
        (df_alarms['Synthetic Rule Result'].str.contains('Synthetic P', case=False, na=False))
    ]

    Synthetic_clearance_issues= pd.DataFrame(columns=issue_columns)
    Synthetic_clearance_issues["Ticket ID"] = Synthetic_clearance_data["Alarm SN"]
    Synthetic_clearance_issues["Ticket_Type"] = "Single"
    Synthetic_clearance_issues["Issue_Name"] = "Synthetic Clearance"
    Synthetic_clearance_issues["vendor"] = Synthetic_clearance_data["Vendor"]
    Synthetic_clearance_issues['vendor'] = Synthetic_clearance_issues['vendor'].replace('NetAct', 'Nokia')
    Synthetic_clearance_issues["HP Ticket ID"] = ""

    return Synthetic_clearance_data,Synthetic_clearance_issues


def Extract_Derived_clearance_issues(df_alarms):

    issue_columns = ["Ticket ID", "HP Ticket ID", "Ticket_Type", "Issue_Name", "vendor"]
    selected_columns = [
        "Alarm Reporting Type",
        "Alarm Name",
        "Raw Alarm Name",
        "Alarm SN",
        "Alarm Coding ID",
        "Alarm Source",
        "Site ID",
        "Location",
        "FM Office",
        "Network Type",
        "Vendor",
        "WE VIP",
        "VIP",
        "Hub",
        "First Occurred On",
        "Cleared On",
        "Duration(hh:mm:ss)",
        'Derived Rule Group ID',
        'Derived Rule Result'
    ]
    df_alarms  = df_alarms[selected_columns]
    df_alarms  = df_alarms[~df_alarms["Derived Rule Result"].str.contains("normal", case=False, na=False)]

    df_parents = df_alarms[['Derived Rule Group ID','Derived Rule Result','Cleared On']]
    df_parents = df_parents[df_parents['Derived Rule Result'].str.contains('Derived P', case=False, na=False)]
    df_parents = df_parents.drop_duplicates(subset=['Derived Rule Group ID'])
    df_parents.rename(columns={'Cleared On':'cleared on Parents'}, inplace=True)

    df_childs  = df_alarms[['Derived Rule Group ID','Derived Rule Result','Cleared On']]
    df_childs  = df_childs[df_childs['Derived Rule Result'].str.contains('Derived C', case=False, na=False)]
    df_childs.rename(columns={'Cleared On':'cleared on Childs'}, inplace=True)

    merged_df = df_parents.merge(df_childs, on='Derived Rule Group ID', how='inner')


    result_df = merged_df.groupby('Derived Rule Group ID').filter(
        lambda group: group['cleared on Childs'].notna().all() and group['cleared on Parents'].isna().all()
    )

    Derived_clearance_data = df_alarms[
        (df_alarms['Derived Rule Group ID'].isin(result_df['Derived Rule Group ID'])) &
        (df_alarms['Derived Rule Result'].str.contains('Derived P', case=False, na=False))
    ]

    Derived_clearance_issues= pd.DataFrame(columns=issue_columns)
    Derived_clearance_issues["Ticket ID"] = Derived_clearance_data["Alarm SN"]
    Derived_clearance_issues["Ticket_Type"] = "Single"
    Derived_clearance_issues["Issue_Name"] = "Derived Clearance"
    Derived_clearance_issues["vendor"] = Derived_clearance_data["Vendor"]
    Derived_clearance_issues['vendor'] = Derived_clearance_issues['vendor'].replace('NetAct', 'Nokia')
    Derived_clearance_issues["HP Ticket ID"] = ""

    return Derived_clearance_data,Derived_clearance_issues

def Extraxt_all_missin_MME_data(df_mme_data,df_alarms):
    issue_columns = ["Ticket ID", "HP Ticket ID", "Ticket_Type", "Issue_Name", "vendor"]

    df_mme_data['eNodeB ID'] = df_mme_data['eNodeB ID'].astype(str)

    # Filter df_alarms for 'S1ap Link Down' alarms and extract 'eNodeB ID' from 'Alarm Location Info'
    df_alarms = df_alarms[['Alarm Name', 'Alarm Location Info']]
    df_alarms = df_alarms[df_alarms['Alarm Name'].str.contains('S1ap Link Down', case=False, na=False)]
    
    df_alarms['eNodeB ID'] = df_alarms['Alarm Location Info'].str.extract(r'eNodeB Id=(\d+)')

    df_alarms.drop_duplicates(subset=['eNodeB ID'], inplace=True)
    df_mme_data = df_mme_data[['eNodeB ID']].drop_duplicates(subset=['eNodeB ID'])

    missing_mme_data = df_alarms.merge(df_mme_data, on='eNodeB ID', how='left', indicator=True)

    missing_mme_data = missing_mme_data[missing_mme_data['_merge'] == 'left_only'].drop(columns=['_merge'])


    missing_mme_data['Vendor'] = missing_mme_data['eNodeB ID'].apply(lambda x: 'HUAWEI' if x.startswith('1') else 'Nokia' if x.startswith('2') else '')
    missing_mme_data = missing_mme_data[['eNodeB ID','Vendor']]

    missing_mme_issues = pd.DataFrame(columns=issue_columns)
    missing_mme_issues["Ticket ID"] = missing_mme_data["eNodeB ID"]
    missing_mme_issues["Ticket_Type"] = "Single"
    missing_mme_issues["Issue_Name"] = "MME Missing Data"
    missing_mme_issues["vendor"] = missing_mme_data["Vendor"]
    missing_mme_issues["HP Ticket ID"] = ""


    return missing_mme_data,missing_mme_issues

def Extract_not_Created_Site_Down_Alarms(df_alarms):
    issue_columns = ["Ticket ID", "HP Ticket ID", "Ticket_Type", "Issue_Name", "vendor"]

    df_alarms = df_alarms[df_alarms['Alarm Name'].str.contains('S1ap Link Down', case=False, na=False)]
    df_alarms = df_alarms[df_alarms['Derived Rule Result'] == 'Normal']

    df_alarms['eNodeB ID'] = df_alarms['Alarm Location Info'].str.extract(r'eNodeB Id=(\d+)')

    df_alarms = df_alarms[['Alarm SN', 'Alarm Source', 'First Occurred On', 'Cleared On', 'eNodeB ID']]

    df_alarms['First Occurred On'] = pd.to_datetime(df_alarms['First Occurred On'], errors='coerce')
    df_alarms['Cleared On'] = pd.to_datetime(df_alarms['Cleared On'], errors='coerce')

    # Filter out rows where duration is less than 15 minutes
    df_alarms = df_alarms[(df_alarms['Cleared On'] - df_alarms['First Occurred On']) >= pd.Timedelta(minutes=15)]

    df_alarms['First Occurred On'] = pd.to_datetime(df_alarms['First Occurred On']).dt.strftime('%Y-%m-%d %H:%M')
    df_alarms['Cleared On'] = pd.to_datetime(df_alarms['Cleared On']).dt.strftime('%Y-%m-%d %H:%M')

    df_alarms = df_alarms.sort_values(by=['First Occurred On', 'eNodeB ID'])

    cairo_sources = ['sawah_usn', 'obr_vUSN', 'oct1st_usn', 'hossary_usn']
    alex_sources = ['smh_vUSN', 'awd_vUSN']

        # Filter data based on Alarm Source for Cairo and Alexandria
    cairo_df = df_alarms[df_alarms['Alarm Source'].str.contains('|'.join(cairo_sources), case=False, na=False)]
    alex_df = df_alarms[df_alarms['Alarm Source'].str.contains('|'.join(alex_sources), case=False, na=False)]

    # Initialize empty DataFrames for grouped results
    grouped_cairo_df = pd.DataFrame()
    grouped_alex_df = pd.DataFrame()

    # Check if cairo_df is not empty before grouping
    if not cairo_df.empty:
        grouped_cairo_df = cairo_df.groupby(['eNodeB ID', 'First Occurred On']).agg(list).reset_index()

    # Check if alex_df is not empty before grouping
    if not alex_df.empty:
        grouped_alex_df = alex_df.groupby(['eNodeB ID', 'First Occurred On']).agg(list).reset_index()

    # Initialize empty DataFrames for filtered results
    filtered_cairo_df = pd.DataFrame()
    filtered_alex_df = pd.DataFrame()

    # Check if grouped_cairo_df is not empty before filtering
    if not grouped_cairo_df.empty:
        filtered_cairo_df = grouped_cairo_df[grouped_cairo_df['Alarm SN'].apply(len) == 4]

    # Check if grouped_alex_df is not empty before filtering
    if not grouped_alex_df.empty:
        filtered_alex_df = grouped_alex_df[grouped_alex_df['Alarm SN'].apply(len) == 2]

    # Concatenate filtered results, handling cases where both are empty
    

    Concatenated_df = pd.concat([filtered_cairo_df, filtered_alex_df], axis=0, ignore_index=True) if not filtered_cairo_df.empty or not filtered_alex_df.empty else pd.DataFrame(columns=[['eNodeB ID', 'First Occurred On', 'Alarm SN', 'Alarm Source','Cleared On']])
    not_Created_Site_Down_Alarms_issues = pd.DataFrame(columns=issue_columns)
    
    if not Concatenated_df.empty:
        Concatenated_df['First Alarm SN'] = Concatenated_df['Alarm SN'].apply(lambda x: x[0] if isinstance(x, list) and len(x) > 0 else None)

        not_Created_Site_Down_Alarms_issues["Ticket ID"] = Concatenated_df["First Alarm SN"]
        not_Created_Site_Down_Alarms_issues["Ticket_Type"] = "Single"
        not_Created_Site_Down_Alarms_issues["Issue_Name"] = "Not Created 4G Site Down Alarm"
        not_Created_Site_Down_Alarms_issues["vendor"] = Concatenated_df["eNodeB ID"].apply(
            lambda x: 'HUAWEI' if isinstance(x, str) and x.startswith('1') else 'Nokia' if isinstance(x, str) and x.startswith('2') else '')
        not_Created_Site_Down_Alarms_issues["HP Ticket ID"] = ""

        Concatenated_df.drop(columns=['First Alarm SN'], inplace=True)

    return Concatenated_df, not_Created_Site_Down_Alarms_issues


def go():
    Raw_Data_input = file_entry_1.get()
    Runnin_Tickets_input = file_entry_2.get()
    try:
        today_date = datetime.now().strftime("%Y-%m-%d")
        output_dir = os.path.join(os.getcwd(), f"Output {today_date}")
        os.makedirs(output_dir, exist_ok=True)

        for filename in os.listdir(Raw_Data_input):
            file_path = os.path.join(Raw_Data_input, filename)

            if os.path.isfile(file_path):
                if "_HP Audit_" in filename:
                    df_alarms = pd.read_csv(file_path)
                elif "Incident Ticket" in filename:
                    df_tickets = pd.read_excel(file_path)     
                elif "mme" in filename:
                    df_mme_data = pd.read_excel(file_path)

        for filename in os.listdir(Runnin_Tickets_input):
            file_path = os.path.join(Runnin_Tickets_input, filename)
            if os.path.isfile(file_path):
                if "Incident Ticket" in filename:
                    df_Running_tickets = pd.read_excel(file_path)
                elif "export" in filename:
                    df_Running_export = pd.read_csv(file_path)
                    # df_Running_export.to_csv("Running_export.csv")

        df_tickets = df_tickets.drop_duplicates(subset=["Ticket ID"])
        df_alarms = df_alarms.sort_values("Group Ticket ID")

        OWS_to_HP_data, precntage_pivot_table = calculate_precentage(df_tickets.copy(), df_alarms.copy())

        FM_SDM_issues = Extract_FM_SDM_Sync_issues(df_tickets.copy(), df_alarms.copy())

        Disk_IO_issues = Extract_Disk_IO_issues(df_tickets.copy(), df_alarms.copy())

        Zero_Cell_data, Zero_Cell_issues = Extract_Zero_Cell_issues(df_tickets.copy())

        cmdb_missing_data, cmdb_missing_data_issues = Extract_cmdb_missing_data( df_tickets.copy())

       
        Ticket_closed_on_OWS_but_running_on_HP_data,Ticket_closed_on_OWS_but_running_on_HP_issues,= Extract_Running_Tickets_on_HP_but_closed_on_OWS(df_Running_tickets.copy(), df_Running_export.copy())

        Not_Sent_Sites_to_HP_Issues = Extract_Not_Sent_Sites_to_HP(OWS_to_HP_data.copy())

        NO_OWS_HP_TICKET_CRAETED_DATA, NO_OWS_HP_TICKET_CRAETED_Issues = (
            Extract_OWS_HP_TICKET_CRAETED(df_alarms.copy())
        )

        Synthetic_clearance_data,Synthetic_clearance_issues = Extract_Synthetic_clearance_issues(df_alarms.copy(),)

        Derived_clearance_data,Derived_clearance_issues = Extract_Derived_clearance_issues(df_alarms.copy())
        MME_OUTPUT_DATA,MME_OUTPUT_ISSUES = Extraxt_all_missin_MME_data(df_mme_data.copy(),df_alarms.copy())
        not_Created_Site_Down_Alarms_Data, not_Created_Site_Down_Alarms_issues  = Extract_not_Created_Site_Down_Alarms(df_alarms.copy())
        merged_issues_df = pd.concat(
            [
                FM_SDM_issues,
                Disk_IO_issues,
                Zero_Cell_issues,
                cmdb_missing_data_issues,
                Ticket_closed_on_OWS_but_running_on_HP_issues,
                Not_Sent_Sites_to_HP_Issues,
                NO_OWS_HP_TICKET_CRAETED_Issues,
                Synthetic_clearance_issues,
                Derived_clearance_issues,
                MME_OUTPUT_ISSUES,
                not_Created_Site_Down_Alarms_issues,
            ],
            axis=0,  # Concatenate along rows
            ignore_index=True,  # Reset the index for the merged dataframe
        )

        merged_issues_df["vendor"] = merged_issues_df["vendor"].replace(
            "Huawei", "HUAWEI"
        )

        issues_pivot_table = pd.pivot_table(
            merged_issues_df,
            index="Issue_Name",  # Keep Issue_Name as index
            columns="vendor",  # Columns (y-axis)
            values="Ticket ID",  # Values to aggregate
            aggfunc="count",  # Aggregation function
            fill_value=0,  # Fill missing values with 0
        )

        # Rename the empty column if present
        if "" in issues_pivot_table.columns:
            issues_pivot_table = issues_pivot_table.rename(columns={"": "Other"})

        # Remove the index name
        issues_pivot_table.index.name = None

        issues_pivot_table.columns.name = "Issue_Name / vendor"


        with pd.ExcelWriter(
            os.path.join(output_dir, "HP Audit Tool Report " + today_date + ".xlsx")
        ) as writer:
            OWS_to_HP_data.to_excel(writer, sheet_name="OWS to HP Data", index=False)

            merged_issues_df.to_excel(writer, sheet_name="Issues Raw Data", index=False)

            precntage_pivot_table.to_excel(
                writer, sheet_name="Pivot Tables", index=False, startrow=1
            )

            issues_pivot_table.to_excel(
                writer, sheet_name="Pivot Tables", index=True, startrow=7
            )

            cmdb_missing_data.to_excel(
                writer, sheet_name="CMDB Missing Data", index=False
            )

            Zero_Cell_data.to_excel(writer, sheet_name="Zero Cells Data", index=False)

            NO_OWS_HP_TICKET_CRAETED_DATA.to_excel(
                writer, sheet_name="No OWS & HP Ticket Created Data", index=False
            )

            Synthetic_clearance_data.to_excel(writer, sheet_name="Synthetic Clearance Data", index=False)

            Derived_clearance_data.to_excel(writer, sheet_name="Derived Clearance Data", index=False)

            MME_OUTPUT_DATA.to_excel(writer, sheet_name="MME Missing Data", index=False)

            not_Created_Site_Down_Alarms_Data.to_excel(writer, sheet_name="Not Created 4G Site Down Alarms", index=False)

        Ticket_closed_on_OWS_but_running_on_HP_data.to_csv(
            os.path.join(
                output_dir, "Running Tickets closed on OWS but running on HP data.csv"
            ),
            index=False,
        )

        wb = load_workbook(
            os.path.join(output_dir, "HP Audit Tool Report " + today_date + ".xlsx")
        )

        ws = wb["Pivot Tables"]
        ws.merge_cells("A1:D1")
        ws["A1"] = "ows to hp report"
        yellow_fill = PatternFill(
            start_color="FFFF00", end_color="FFFF00", fill_type="solid"
        )
        ws["A1"].fill = yellow_fill
        ws["A1"].alignment = Alignment(horizontal="center", vertical="center")

        ws.merge_cells("A7:C7")
        ws["A7"] = "issues pivot table"
        ws["A7"].fill = yellow_fill
        ws["A7"].alignment = Alignment(horizontal="center", vertical="center")

        wb.save(
            os.path.join(output_dir, "HP Audit Tool Report " + today_date + ".xlsx")
        )
        send_mail(precntage_pivot_table,issues_pivot_table,output_dir,today_date)
        messagebox.showinfo("Finished", 'Report Generated')
        # messagebox.showinfo("Success", f"Processing completed successfully. Results saved in {output_file_path}")
        root.destroy()
        # os.startfile(output_file_path)

    except Exception as e:
        messagebox.showerror("Error", f"An error occurred: {str(e)}")
        print(e)


def start():
    try:
        go()
    except Exception as e:
        messagebox.showerror("Error", str(e))


def cancel():
    if messagebox.askokcancel("Quit", "Do you want to quit?"):
        root.destroy()


def browse_directory(entry):
    directory_path = filedialog.askdirectory(title="Select Folder")
    if directory_path:
        entry.delete(0, customtkinter.END)
        entry.insert(0, directory_path)


def browse_file(entry):
    file_path = filedialog.askopenfilename(
        filetypes=[("Excel files", "*.xlsx *.xlsb"), ("All files", "*.*")]
    )
    entry.delete(0, customtkinter.END)
    entry.insert(0, file_path)



# Functions for editing email lists
def edit_emails(email_type):
    def save_emails():
        updated_emails = email_text.get("1.0", "end").strip().split("\n")
        email_data[email_type] = updated_emails
        with open(email_file, "w") as file:
            json.dump(email_data, file)
        edit_window.destroy()

    edit_window = customtkinter.CTkToplevel(root)
    edit_window.title(f"Edit {email_type.replace('_', ' ').title()}")
    edit_window.geometry("400x350")

    # Make the window appear on top
    edit_window.transient(root)
    edit_window.grab_set()
    edit_window.focus()

    email_label = customtkinter.CTkLabel(edit_window, text=f"Edit {email_type.replace('_', ' ').title()}:", font=("Roboto", 14, "bold"))
    email_label.pack(pady=10)

    email_text = customtkinter.CTkTextbox(edit_window, width=350, height=200)
    email_text.pack(pady=10)
    email_text.insert("1.0", "\n".join(email_data[email_type]))

    save_button = customtkinter.CTkButton(edit_window, text="Save", command=save_emails, hover_color="green", font=("Roboto", 12, "bold"))
    save_button.pack(pady=10)

# Main window setup
customtkinter.set_appearance_mode("dark")  # Set appearance mode to dark
customtkinter.set_default_color_theme("dark-blue")  # Set theme

root = customtkinter.CTk()
root.geometry("600x500")
root.columnconfigure((0, 1, 2), weight=1)  # Balance column space
root.rowconfigure((0, 1, 2, 3, 4), weight=1)  # Balance row space
root.title("HP Audit Tool")

# Title Frame
title_frame = customtkinter.CTkFrame(master=root, corner_radius=10)
title_frame.grid(row=0, column=0, columnspan=3, padx=10, pady=10, sticky="ew")
title_label = customtkinter.CTkLabel(
    master=title_frame,
    text=" HP Audit Tool ",
    font=("Roboto", 26, "bold"),
    text_color="orange",
)
title_label.pack(pady=10)

# File Selection Frame
file_selection_frame = customtkinter.CTkFrame(master=root, corner_radius=10)
file_selection_frame.grid(row=1, column=0, columnspan=3, padx=10, pady=10, sticky="ew")
file_selection_frame.columnconfigure((0, 1, 2), weight=1)


RAW_default_path = customtkinter.StringVar(value=r'D:\Andrew\HP Audit\HP Daily Audit\Raw Input Data')
Running_default_path = customtkinter.StringVar(value=r'D:\Andrew\HP Audit\HP Daily Audit\Running Tickets')

file_label_1 = customtkinter.CTkLabel(
    file_selection_frame,
    text="Select RAW Data Folder :",
    anchor="w",
    font=("Roboto", 14, "bold"),
)
file_label_1.grid(row=0, column=0, padx=20, pady=20, sticky="w")

file_entry_1 = customtkinter.CTkEntry(file_selection_frame, width=400)
file_entry_1.grid(row=1, column=0, padx=10, pady=10, sticky="ew")

browse_button_1 = customtkinter.CTkButton(
    file_selection_frame,
    text="Browse",
    command=lambda: browse_directory(file_entry_1),
    width=120,
    hover_color="green",
    text_color="Black",
    font=("Roboto", 12, "bold"),
)
browse_button_1.grid(row=1, column=1, padx=10, pady=10)

file_label_2 = customtkinter.CTkLabel(
    file_selection_frame,
    text="Select Running Tickets Folder :",
    anchor="w",
    font=("Roboto", 14, "bold"),
)
file_label_2.grid(row=2, column=0, padx=20, pady=20, sticky="w")

file_entry_2 = customtkinter.CTkEntry(file_selection_frame, width=400)
file_entry_2.grid(row=3, column=0, padx=10, pady=10, sticky="ew")

browse_button_2 = customtkinter.CTkButton(
    file_selection_frame,
    text="Browse",
    command=lambda: browse_directory(file_entry_2),
    width=120,
    hover_color="green",
    text_color="Black",
    font=("Roboto", 12, "bold"),
)
browse_button_2.grid(row=3, column=1, padx=10, pady=10)

# Email Buttons Frame
email_button_frame = customtkinter.CTkFrame(master=root, corner_radius=10)
email_button_frame.grid(row=2, column=0, columnspan=3, padx=10, pady=10, sticky="ew")

receiver_button = customtkinter.CTkButton(
    master=email_button_frame,
    text="Edit Receiver Emails",
    command=lambda: edit_emails("receiver_email"),
    hover_color="blue",
    font=("Roboto", 14, "bold"),
)
receiver_button.grid(row=0, column=0, padx=10, pady=10)

cc_button = customtkinter.CTkButton(
    master=email_button_frame,
    text="Edit CC Emails",
    command=lambda: edit_emails("cc_email"),
    hover_color="blue",
    font=("Roboto", 14, "bold"),
)
cc_button.grid(row=0, column=1, padx=10, pady=10)

# Buttons Frame
button_frame = customtkinter.CTkFrame(master=root, corner_radius=10)
button_frame.grid(row=3, column=0, columnspan=3, padx=10, pady=10, sticky="ew")
button_frame.columnconfigure((0, 1, 2), weight=1)

start_button = customtkinter.CTkButton(
    master=button_frame,
    text="Start",
    command=start,
    corner_radius=8,
    hover_color="#FFC000",
    text_color="Black",
    width=100,
    font=("Roboto", 14, "bold"),
)
start_button.grid(row=0, column=0, padx=10, pady=10, sticky="e")

cancel_button = customtkinter.CTkButton(
    master=button_frame,
    text="Cancel",
    command=cancel,
    hover_color="#FF3030",
    text_color="Black",
    width=100,
    font=("Roboto", 14, "bold"),
)
cancel_button.grid(row=0, column=2, padx=10, pady=10, sticky="w")

root.mainloop()
