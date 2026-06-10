#This code has been written by Florian Demir
#Python version 3.14.3
#Pegasus and Kvandal infobrick integration

# Libraries

import json
import pandas as pd
import time
import requests
import re
from openpyxl import load_workbook
from pathlib import Path
import unicodedata 


# Fuzyy alghoritm

try:
    from rapidfuzz import process, fuzz
except ImportError:
    raise ("First pip install rapidfuzz library to you terminal, then try to run it")

#SESSION CREDENTIALS

ASPX_SESSION_ID = "tdomnne15mvti25u124mfgst"
ASPX_AUTH = "31FD541E860756537264E15E3DAB1847AD777C439D01455ADFE7AD320CB306930D40EBDE1E88F67305E2500F6F52159289E512088B62664220B609BCB5CF7AC577190CE05B6D4FF9421FB8C367473F12464C73056BE2EFD12C14C4E16788D8E5C6F9B6D312E72659DA1ECB4FB5A389FF0BC97AE9BF9B80444D9E9454C7D4C873"


#Base Folder

BASE_FOLDER = Path(r"C:\Users\FlorianDemir\Desktop\Desktop_October\HSE Global Dashboard 2026\HSE Infobrick HR System") 

# Output Folder 

OUTPUT_FOLDER = BASE_FOLDER / "Output_folder"
OUTPUT_FOLDER.mkdir(exist_ok=True)



# First Week- CW-23

FROM_DATE = "2026-06-01"
TO_DATE = "2026-06-07"


REPORT_ID = "2635d896-2105-4daf-938d-c250cf371e6b"

# Fuzzy Logic config (Don't pick number less than 0.65)

MATCH_THRESHOLD = 75

SITES = {
    "Kvandal": {
        "site_id": "d5c24017-fb45-47fb-a647-4955872c3ec3",
        "hse_file": BASE_FOLDER / "HSE_Working_Days_Kvandal.xlsx",
        "output_file":OUTPUT_FOLDER / "HSE_Working_Days_Kvandal_UPDATED.xlsx",
    },
    "Pegasus": {
        "site_id":"3eced47a-cedb-4590-975b-538aa7cc98d3",
        "hse_file": BASE_FOLDER / "HSE_Working_Days_Pegasus.xlsx",
        "output_file": OUTPUT_FOLDER / "HSE_Working_Days_Pegasus_UPDATED.xlsx",
    },
}

# Manual Name Mapping
MANUAL_NAME_MAPPING = {
    "pedro teixeira": "pedro miguel teixeira",
    "gareth mcmahon": "gareth thomas mc mahon",
    "daniel zade": "daniel hoseinzade",
    
}

#Functions

def get_week_column(from_date:str) -> str:
    date_value =pd.to_datetime(from_date)
    iso =date_value.isocalendar()
    return f"CW{int(iso.week):02d}-{int(iso.year)}"

#Standart Names for Days on Site Excel file mapping

def normalize_name(name):
    if pd.isna(name):
        return ""
    name= str(name).strip().lower()
    name = name.replace(",", " ")
    name = name.replace("-", " ")
    name = name.replace("'", "")
    name = " ".join(name.split())
    name = unicodedata.normalize("NFKD", name)
    name = "".join(char for char in name if unicodedata.combining(char))
    return name

# infobric and Employee Table name match

def convert_infobric_name(name):
    if pd.isna(name):
        return ""
    name = str(name).strip()
    if "," not in name:
        return name
    last_name, first_name =name.split(",", 1)
    return f"{first_name.strip()}{last_name.strip()}"


# We need to create a new session for data pulling

def create_session():
    session = requests.session()
    session.cookies.update({
        "ASP.NET_SessionId": ASPX_SESSION_ID,
        ".ASPXAUTH": ASPX_AUTH,
    })
    session.headers.update({
        "X-Requested_With": "XMLHttpRequest",
        "Accept": "application/json, text/javascript, */*; q=o.01",
    })
    return session

# Let's create a function for download report

def download_infobric_report(site_name, site_id, from_date, to_date):
    session = create_session()
    
    #Site Url -> Check Network tab after click download button
    
    set_site_url = (
        "https://site.infobric.com/Site/default.aspx/SetCurrentSite"
    )
    #Site Payload -> Check Payload tab after click download button
    site_payload = {
        "siteID": site_id
    }
    r=session.post(
        set_site_url,
        json=site_payload
    )
    print("SetCurrentSite:", r.status_code)
    print("Site", site_id)
    
    #FILTERS -> Use wisely 
    
    
    # Pegasus -> Company Search String = "cts"
    # Kvandal -> Company Search String = ""
    # Pegasus -> Show Only Present = True or False
    # Kvandal -> Show Only Present = True of False
    

    
    criteria = {
        "SiteID": site_id,
        "SiteName": None,
        "FromDateAsString": from_date,
        "ToDateAsString": to_date,
        "CompanySearchString": None,
        "SiteWorkGroupName": "",
        "EmployeeSearchString": None,
        "HmsCardNumberSearchString": None,
        "ShowOnlyPresent": True,
        "IsTimeTrackingReport": True,
    }
    
    payload = {
        "reportCriteriaJson": json.dumps(criteria)
    }
    print("CRITERIA")
    print(json.dumps(criteria))
    print(f"\nCreating report for {site_name}...")
    
    response = session.post(
        "https://site.infobric/Reports/ReportGeneration/Fileloader.aspx",
        json=payload,
    )
    response.raise_for_status()
    session_name = response.json()["d"]
    
    # Load dataset from Infobric
    loader_url= (
        "https://site.infobric/Reports/ReportGeneration/Fileloader.aspx"
        f"?ReportId={REPORT_ID}"
        "&ReportName=Presence%20Times"
        "&ExportType = 3"
        f"&UniqueReportCriteriaSessionName={session_name}"
    )
    response = session.get(loader_url)
    print(response.text[:500])
    response.raise_for_status()
    
    # First Match
    match= re.search(
        r'hiddenReportAccessLogId".*?value="([a-f0-9\-]{36})"',
        response.text,
        re.IGNORECASE | re.DOTALL,
    )
    if not match:
        raise Exception(f"AccessLogID not found for {site_name}")
    access_log_id = match.group(1)
    print(f"\n{site_name}")
    print("Session Name:", session_name)
    print("AccessLogID", access_log_id)
    while True:
        status_response = session.post(
            "https://site.infobric/Reports/ReportGeneration/Fileloader.aspx",
            json= {"reportAccessLogIdAsString": access_log_id},
        )
        result = json.loads(status_response.json()["d"])
        status = result["Status"] 
        print(f"{site_name} status:", status)
        if status == "1":
            time.sleep(2)
            continue
        if status in ["3", "31", "32"]:
            raise Exception(f"{site_name} reaport failed. Status= {status}")
        break
    download_url =(
        "https://site.infobric.com/Reports/ReportGeneration/"
        f"GetFile.aspx?AccessLogID= {access_log_id}"
    )
    output_path = OUTPUT_FOLDER / f"{site_name}_presence_times.xlsx"
    response= session.get(download_url)
    response.raise_for_status()
    with open(output_path, "wb") as file:
        file.write(response.content)
    print(f"Downloaded :{output_path}")
    return output_path

def clean_infobric_report(file_path):
    df =pd.read_excel(file_path, header=None)
    df.columns =[
        "Ignore",
        "Company",
        "Person",
        "Hms_Card_Number",
        "Title",
        "Birthdate",
        "Day1",
        "Day2",
        "Day3",
        "Day4",
        "Day5",
        "Day6",
        "Day7",
        "Total_Hours",
        "Presence_Days",
        "Hours_Per_day",
    ]
    
    employees = df.iloc[14:].copy()
    employees = employees[employees["Person"].notna()]
    employees["Employee_Name"] = employees["Person"].apply(convert_infobric_name)
    employees["Normalized_Name"] = employees["Employee_Name"].apply(normalize_name)
    employees["Days_On_Site"] = pd.to_numeric(
        employees["Presence_Days"],
        errors="coerce"
    ).fillna(0).astype(int)
    employees = employees[employees["Days_On_Site"] > 0]
    print("Rows before filter:" ,len(employees))
    print(
        employees[
            ["Person", "Presence_Days"]
        ].head(100)
    )
    employees["Days_On_Site"] = pd.to_numeric(
        employees["Presence_Days"],
        errors="coerce"
    ).fillna(0).astype(int)
    print(
        employees["Days_On_Site"].value_counts().head(20)
    )
    return employees[["Employee_Name", "Normalized_Name", "Days_On_Site"]]


def update_hse_file(site_name, hse_file, output_file, infobric_df, week_column):
    print (f"\nUpdating HSE file for {site_name}...")
    if output_file.exists():
        wb = load_workbook(output_file)
    else:
        wb = load_workbook(hse_file)
    ws = wb["Employee_Working_Days"]
    headers = [cell.value for cell in ws[1]]
    if "Name" not in headers:
        raise Exception(f"'Name' column not found in {hse_file}")
    if week_column not in headers:
        raise Exception(f"'{week_column}' column not found in {hse_file}")
    name_col = headers.index("Name") + 1
    week_col = headers.index(week_column) + 1
    infobric_lookup = dict(
        zip(infobric_df["Normalized_Name"], infobric_df["Days_On_Site"])
    )
    infobric_names = list(infobric_lookup.keys())
    match_rows = []
    for row in range(2, ws.max_row +1):
        hse_name =ws.cell(row=row, column=name_col).value
        
        if not hse_name:
            continue
        normalized_hse_name = normalize_name(hse_name)
        manual_match = MANUAL_NAME_MAPPING.get(normalized_hse_name)
        if manual_match and manual_match in infobric_lookup:
            days = infobric_lookup[manual_match]
            ws.cell(row=row, column=week_col).value = days
            status = "Manual Match"
            match_rows.append({
                "Site": site_name,
                "HSE_Name": hse_name,
                "Matched_Infobric_Name": manual_match,
                "Match_Score": 100,
                "Days_On_Site": days,
                "Status": status,
            })

    wb.save(output_file)
    print(f"Saved: {output_file}")
    return pd.DataFrame(match_rows)

def main():

    all_match_reports = []

    for from_date, to_date in [
        (FROM_DATE, TO_DATE)
    ]:

        week_column = get_week_column(from_date)

        print("\n" + "=" * 60)
        print("Processing:", week_column)
        print("=" * 60)

        for site_name, config in SITES.items():

            infobric_file = download_infobric_report(
                site_name=site_name,
                site_id=config["site_id"],
                from_date=from_date,
                to_date=to_date,
            )

            infobric_df = clean_infobric_report(infobric_file)

            print(
                f"{site_name} Infobric employees with days > 0:",
                len(infobric_df)
            )

            match_report = update_hse_file(
                site_name=site_name,
                hse_file=config["hse_file"],
                output_file=config["output_file"],
                infobric_df=infobric_df,
                week_column=week_column,
            )

            all_match_reports.append(match_report)

    final_match_report = pd.concat(
        all_match_reports,
        ignore_index=True
    )

    match_report_path = OUTPUT_FOLDER / "Match_Report.xlsx"

    final_match_report.to_excel(
        match_report_path,
        index=False
    )

    print("\nFinished.")
    print("Match report:", match_report_path)










