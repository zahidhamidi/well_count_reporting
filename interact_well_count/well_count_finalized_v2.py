import pandas as pd
from tqdm.auto import tqdm
import sys
from datetime import datetime
import io
import os
import time
import re
import warnings
import logging
from well_count_country_code_list import country_code
import numpy as np
import streamlit as st

logging.info(f"Starting well count reporting tool...")



#---------------------------------------------------------------------

# Define your active well file path here
# file_path = r"C:\Users\ZHamid2\Downloads\Monthy Active Well Report 20250719.xlsx"

#---------------------------------------------------------------------


def process_wellcount(uploaded_file):
    
    from well_count_country_code_list import country_code

    # Get the current date and format it as YYYY-MM-DD
    current_date = datetime.now().strftime("%Y-%m-%d")

    warnings.simplefilter(action='ignore', category=UserWarning)
    pd.options.mode.chained_assignment = None  # default='warn'

    logging.basicConfig(level=logging.INFO, format="[%(asctime)s] - %(message)s", datefmt="%Y-%m-%d %H:%M:%S", force=True)

    file_path = uploaded_file.getvalue()




    business_unit = {
        "items": [
        "O003-Reservoir Performance",
        "O004-Well Construction",
        "O007-Integrated Well Construction",
        "O382-IWC Project Management",
        "O472-TS Production Testing",
        "O476-TS Laboratories",
        "O479-TS Downhole Reservoir Testing",
        "O524-D&M High Tier",
        "O525-D&M High Volume",
        "O527-Geoservices",
        "O537-Well Services Well Integrity",
        "O537-WS Well Integrity",
        "O538-Well Services Production Services",
        "O538-WS Production Services",
        "O539-Well Intervention",
        "O539-Well Services Well Intervention",
        "O539-WS Well Intervention",
        "O551-Reservoir Performance",
        "O551-Wireline Evaluation Services",
        "O551-WL Evaluation Services",
        "O552-Wireline Production Services",
        "O552-WL Evaluation Services",
        "O552-WL Production Services",
        "O553-Wireline Slickline",
        "O573-TS Surface Testing",
        "O863-Drilling Tools and Services",
        "O867-B&AT Smith Bits",
        "O881-M-I SWACO Drilling Solutions"
        "O886-M-I SWACO Dynamic Pressure Management",
        ]
    }


    segments = {
        "WL" : ["O003-Reservoir Performance",
                "O551-Wireline Evaluation Services",
                "O551-WL Evaluation Services",
                "O551-Reservoir Performance",
                "O552-WL Evaluation Services",
                "O552-Wireline Production Services",
                "O552-WL Production Services",
                "O553-Wireline Slickline"],

        "WS" : ["O537-Well Services Well Integrity",
                "O537-WS Well Integrity",
                "O538-WS Production Services",
                "O538-Well Services Production Services",
                "O539-Well Intervention",
                "O539-WS Well Intervention",
                "O539-Well Services Well Intervention"],

        "TST" : ["O573-TS Surface Testing",
                "O472-TS Production Testing",
                "O476-TS Laboratories",
                "O479-TS Downhole Reservoir Testing"],

        "D&M" : ["O004-Well Construction",
                "O007-Integrated Well Construction",
                "IDS Project Management",
                "O524-D&M High Tier",
                "O525-D&M High Volume",
                "O886-M-I SWACO Dynamic Pressure Management",
                "O881-M-I SWACO Drilling Solutions",
                "O527-Geoservices",
                "O382-IWC Project Management",
                "O867-B&AT Smith Bits",
                "O863-Drilling Tools and Services"]
    }

    def pre_qc_check(df, source_label):
        
        logging.info(f"Checking issues in file column values...")
        required_columns = ["Business Area", "Geomarket"]
        issues = []

        # Ensure required columns exist
        for col in required_columns:
            if col not in df.columns:
                raise ValueError(f"Missing required column: '{col}'")

        # Check rows
        for idx, row in df.iterrows():
            for col in required_columns:
                value = row[col]
                if pd.isnull(value) or (isinstance(value, str) and value.strip() == ""):
                    issues.append({
                        "Source": source_label,
                        "Row Number": idx + 1,  # 1-based index
                        "Issue": col
                    })

        return issues

    # Read Excel file into a pandas DataFrame
    logging.info(f"Reading uploaded file...")

    # Define the columns to be read as strings
    text_columns = {"timestamp": str, "Date": str}

    # Europe Data
    df_europe = pd.read_excel(file_path, sheet_name="Europe Raw Data", dtype=text_columns)
    df_europe['Date'] = pd.to_datetime(df_europe['Date']).dt.date
    df_europe_well = pd.read_excel(file_path, sheet_name="Europe Well Data", dtype=text_columns)
    df_europe_well["Country Code"] = ''
#     df_europe_well['Date'] = pd.to_datetime(df_europe_well['Date']).dt.date

    # Houston Data
    df_houston = pd.read_excel(file_path, sheet_name="Houston Raw Data", dtype=text_columns)
    df_houston['Date'] = pd.to_datetime(df_houston['Date']).dt.date
    df_houston_well = pd.read_excel(file_path, sheet_name="Houston Well Data", dtype=text_columns)
    df_houston_well["Country Code"] = ''
#     df_houston_well['Date'] = pd.to_datetime(df_houston_well['Date']).dt.date



    # QC bad rows in raw data
    bad_rows_europe = pre_qc_check(df_europe, "Europe")
    bad_rows_houston = pre_qc_check(df_houston, "Houston")

    # Combine results into a DataFrame with source labels
    combined_bad_rows = pd.DataFrame(
    {
    "Source": ["Europe"] * len(bad_rows_europe) + ["Houston"] * len(bad_rows_houston),
    "Row Number": bad_rows_europe + bad_rows_houston
    }
    )

    #   # Print results
    #   if not combined_bad_rows.empty:
    #     logging.info("Rows with issues detected:")
    #     logging.info(combined_bad_rows)

    #     # Export to text file
    #     with open("bad_rows.txt", "w", encoding="utf-8") as f:
    #         f.write(combined_bad_rows.to_string(index=False))

    #   else:
    #     logging.info("All required columns are valid in both datasets.")


    #   # for exclusion only
    #   df_europe_ex = df_europe
    #   df_houston_ex = df_houston


    # Create a regex pattern to match any of the items in `business_unit["items"]`
    pattern = '|'.join(map(re.escape, business_unit["items"]))

    # Filter for partial matches in the "Segment" column
    df_europe_well_all = df_europe_well[df_europe_well["Segment"].str.contains(pattern, case=False, na=False)]
    df_houston_well_all = df_houston_well[df_houston_well["Segment"].str.contains(pattern, case=False, na=False)]

    # Rows that did NOT match the pattern
    df_europe_well_excluded_segment = df_europe_well[~df_europe_well["Segment"].str.contains(pattern, case=False, na=False)]
    df_houston_well_excluded_segment = df_houston_well[~df_houston_well["Segment"].str.contains(pattern, case=False, na=False)]

    df_europe_excluded_segment = df_europe[~df_europe["Business Area"].str.contains(pattern, case=False, na=False)]
    df_houston_excluded_segment = df_houston[~df_houston["Business Area"].str.contains(pattern, case=False, na=False)]

    df_europe_well_all = df_europe_well_all[
    df_europe_well_all['Country'].notna() & (df_europe_well_all['Country'] != '')]

    df_houston_well_all = df_houston_well_all[
    df_houston_well_all['Country'].notna() & (df_houston_well_all['Country'] != '')]


    excluded_wells_europe_well_tab = df_europe_well_excluded_segment["Segment"]
    excluded_wells_houston_well_tab = df_houston_well_excluded_segment["Segment"]
    excluded_wells_europe_data_tab = df_europe_excluded_segment["Business Area"]
    excluded_wells_houston_data_tab = df_houston_excluded_segment["Business Area"]

    # Combine all lists
    all_excluded_segments = (
    list(excluded_wells_europe_well_tab) +
    list(excluded_wells_houston_well_tab) +
    list(excluded_wells_europe_data_tab) +
    list(excluded_wells_houston_data_tab))

    all_excluded_segments = list(set(all_excluded_segments))


    # Remove NaN, None, and blank values
    cleaned_segments = [seg for seg in all_excluded_segments if pd.notna(seg) and str(seg).strip() != ""]

    # Get unique and sorted values
    unique_excluded_segments = sorted(set(cleaned_segments))

    # Print each on a new line
    logging.info(f"\033[93mIssues with Business Area...\033[0m\n")

    # Filter out unwanted values
    cleaned_segments = [
    segment for segment in unique_excluded_segments
    if segment.strip() != "--------------" and "rows affected" not in segment.lower()]

    # Print the cleaned values
    for segment in cleaned_segments:
        if "null" in str(segment).lower().strip():
            print("\033[93m" + str(segment) + "\033[0m\n")
            print("\n")
        else:
                pass
                # logging.info("No issues with Business Area")





    # Track excluded due to Country filtering
    df_europe_well_excluded_country = df_europe_well_all[~(df_europe_well_all['Country'].notna() & (df_europe_well_all['Country'] != ''))]
    df_houston_well_excluded_country = df_houston_well_all[~(df_houston_well_all['Country'].notna() & (df_houston_well_all['Country'] != ''))]



    # Replace country codes with full names
    df_europe["Assigned Country Full Name"] = df_europe["Assigned Country"].map(country_code).fillna(df_europe["Assigned Country"])
    df_houston["Assigned Country Full Name"] = df_houston["Assigned Country"].map(country_code).fillna(df_houston["Assigned Country"])

    # Get full country names from the dictionary
    included_countries = set(country_code.values())

    # Write to text file
    with open("included_countries.txt", "w", encoding="utf-8") as f:
        for country in included_countries:
                f.write(country + "\n")

    # Write to text file
    with open("included_countries_dict.txt", "w", encoding="utf-8") as f:
        f.write(str(country_code))



    #   # Keep rows where 'Country' is NOT in the full name list
    #   df_europe_well_country_filtered = df_europe_well[
    #     df_europe_well["Country"].notna() &
    #     ~df_europe_well["Country"].isin(included_countries)] 

    #   # Keep rows where 'Country' is NOT in the full name list
    #   df_houston_well_country_filtered = df_houston_well[
    #     df_houston_well["Country"].notna() &
    #     ~df_houston_well["Country"].isin(included_countries)]

    #   # Keep rows where 'Country' is NOT in the full name list
    #   df_europe_country_filtered = df_europe[
    #     df_europe["Assigned Countryv Full Name"].notna() &
    #     ~df_europe["Assigned Country Full Name"].isin(included_countries)]  

    #   # Keep rows where 'Country' is NOT in the full name list
    #   df_houston_country_filtered = df_houston[
    #     df_houston["Assigned Country Full Name"].notna() & ~df_houston["Assigned Country Full Name"].isin(included_countries)]

    #   excluded_countries_europe_well_tab = df_europe_well_country_filtered["Country"]
    #   excluded_countries_houston_well_tab = df_houston_well_country_filtered["Country"]
    #   excluded_countries_europe_data_tab = df_europe_country_filtered["Assigned Country Full Name"]
    #   excluded_countries_houston_data_tab = df_houston_country_filtered["Assigned Country Full Name"]

    #   print(excluded_countries_europe_data_tab)
    #   print(excluded_countries_europe_well_tab)

    # Concatenate by region first
    # Combine by region using FULL country names
    df_combined_europe = pd.concat([
    df_europe[["Assigned Country Full Name"]].rename(columns={"Assigned Country Full Name": "Country"}),
    df_europe_well[["Country"]]], ignore_index=True)

    df_combined_houston = pd.concat([
    df_houston[["Assigned Country Full Name"]].rename(columns={"Assigned Country Full Name": "Country"}),
    df_houston_well[["Country"]]], ignore_index=True)

    df_all_filtered = pd.concat([df_combined_europe, df_combined_houston])



    # ✅ Use exact matching for exclusion
    df_all_filtered = df_all_filtered[
    df_all_filtered["Country"].notna() &
    ~df_all_filtered["Country"].isin(included_countries)]



    #   # ✅ Use exact matching for exclusion
    #   df_filtered_europe = df_combined_europe[
    #     df_combined_europe["Country"].notna() &
    #     ~df_combined_europe["Country"].isin(included_countries)]

    #   df_filtered_houston = df_combined_houston[
    #     df_combined_houston["Country"].notna() &
    #     ~df_combined_houston["Country"].isin(included_countries)]



    #   # Combine filtered data and tag source
    #   df_all_filtered = pd.concat([
    #     df_filtered_europe.assign(Source="Europe"),
    #     df_filtered_houston.assign(Source="Houston")], ignore_index=True)

    # Clean and deduplicate
    all_excluded_countries = df_all_filtered["Country"].tolist()
    cleaned_countries = [seg for seg in all_excluded_countries if pd.notna(seg) and str(seg).strip() != ""]
    unique_excluded_countries = sorted(set(cleaned_countries))

    # Output
    logging.info("\033[93mIssues with Country Name...\033[0m\n")
    # Filter out unwanted values (e.g., '-------' or any dash-only strings)
    cleaned_countries = [
    cty for cty in unique_excluded_countries
    if cty.strip() and not set(cty.strip()) <= {"-"}]

    # Print the cleaned values
    if cleaned_countries:

            for cty in cleaned_countries:
                print("\033[93m" + str(cty) + "\033[0m\n")
                
    else:
        logging.info("No issues with Country Name")




    #   # Combine all lists
    #   all_excluded_countries = (
    #     list(excluded_countries_europe_well_tab) +
    #     list(excluded_countries_houston_well_tab) +
    #     list(excluded_countries_europe_data_tab) +
    #     list(excluded_countries_houston_data_tab))

    #   all_excluded_countries = list(set(all_excluded_countries))


    #   # Remove NaN, None, and blank values
    #   cleaned_countries = [seg for seg in all_excluded_countries if pd.notna(seg) and str(seg).strip() != ""]

    #   # Get unique and sorted values
    #   unique_excluded_countries = sorted(set(cleaned_countries))

    #   # Print each on a new line
    #   logging.info(f"Retrieving excluded countries...")
    #   for cty in unique_excluded_countries:
    #     print(cty)
    #   print("\n")





    # Mark rows in df_europe where WellName is not in df_europe_well_all["WellName"]
    df_europe['Mark'] = df_europe.apply(lambda row: 'Not in well tab' if row['Well Name'] not in df_europe_well_all['WellName'].values else '', axis=1)
    #   df_europe["Reference Column"] = df_europe.astype(str).agg(' '.join, axis=1)


    # Mark rows in df_houston where WellName is not in df_houston_well_all["WellName"]
    df_houston['Mark'] = df_houston.apply(lambda row: 'Not in well tab' if row['Well Name'] not in df_houston_well_all['WellName'].values else '', axis=1)
    #   df_houston["Reference Column"] = df_houston.astype(str).agg(' '.join, axis=1)

    #   # Define Downloads folder path
    #   downloads_folder = os.path.join(os.path.expanduser("~"), "Downloads")

    #   # Define file paths
    #   df_europe_path = os.path.join(downloads_folder, "df_europe_marked.xlsx")
    #   df_houston_path = os.path.join(downloads_folder, "df_houston_marked.xlsx")

    #   # Export to Excel
    #   df_europe.to_excel(df_europe_path, index=False)
    #   df_houston.to_excel(df_houston_path, index=False)



    OAT =  {"ACE": ["Angola",
                    "Botswana",
                    "Burundi",
                    "Central African Republic",
                    "Congo The Democratic Republic",
                    "Congo",
                    "Congo","Congo The Democratic Republic",
                    "Djibouti","Eritrea","Ethiopia",
                    "Gabon",
                    "Kenya",
                    "Madagascar",
                    "Malawi",
                    "Mauritius",
                    "Mozambique",
                    "Namibia",
                    "Republic of South Sudan",
                    "Reunion",
                    "Rwanda",
                    "Seychelles",
                    "Somalia",
                    "South Africa",
                    "South Sudan",
                    "Tanzania",
                    "Tanzania",
                    "Uganda",
                    "Zambia",
                    "Zimbabwe"],
            

            "EUR": ["Spain",
                    "Slovakia",
                    "Serbia",
                    "Slovenia",
                    "Israel",
                    "Cyprus",
                    "Germany",
                    "Italy",
                    "Poland",
                    "Romania",
                    "Turkey",
                    "Ukraine",
                    "United Kingdom",
                    "Netherlands",
                    "Switzerland",
                    "Albania",
                    "Armenia",
                    "Austria",
                    "Belgium",
                    "Bosnia Herzegovina",
                    "Bulgaria",
                    "Croatia",
                    "Croatia (Local Name: Hrvatska)",
                    "Czech Republic",
                    "Estonia",
                    "Falkland Islands",
                    "Faroe Island",
                    "Finland",
                    "France",
                    "Greece",
                    "Hungary",
                    "Iceland",
                    "Ireland",
                    "Latvia",
                    "Lithuania",
                    "Luxembourg",
                    "Moldova",
                    "Monaco",
                    "Montenegro",
                    "Portugal"],

            "SCA": ["Norway",
                    "Denmark",
                    "Greenland",
                    "Sweden"],

            "NAW": ["Liberia",
                    "Cameroon",
                    "Ghana",
                    "Cote D'ivoire",
                    "Cote d'Ivoire",
                    "Cote D’ivoire",
                    "cote",
                    "Nigeria",
                    "Gambia",
                    "Benin",
                    "Burkina Faso",
                    "Equatorial Guinea",
                    "Guinea",
                    "Guinea-Bissau",
                    "Ivory Coast",
                    "Liberia",
                    "Mauritania",
                    "Sao Tome and Principe",
                    "Sao Tome",
                    "Senegal",
                    "Sierra Leone",
                    "Togo"],

            "BRZ": ["Brazil",
                    "Uruguay"],

            "GTC": [
                    "Trinidad & Caribbean",
                    "Trinidad Caribbean",
                    "Suriname",
                    "Aruba",
                    "Barbados",
                    "Bermuda",
                    "Curacao",
                    "French Guyana",
                    "Guyana",
                    "Grenada",
                    "Saint Kitts and Nevis",
                    "Kitts",
                    "Trinidad and Tobago",
                    "Trinidad Tobago"],

            "MCA": ["Bahamas",
                    "Cuba",
                    "Guatemala",
                    "Venezuela",
                    "Belize",
                    "Brit.Virgin Is.",
                    "British Virgin Island",
                    "Virgin Island",
                    "Cayman Islands",
                    "Costa Rica",
                    "Dominican Republic",
                    "El Salvador",
                    "Haiti",
                    "Honduras",
                    "Jamaica",
                    "Mexico",
                    "Nicaragua",
                    "Panama",
                    "Puerto Rico",
                    "Venezuela",
                    "Virgin Islands"],

            "NAO": ["O2",
                    "L2CZ"]
    }


    MENA = {

    "NAF": ["Algeria",
            "Tunisia",
            "Libya",
            "Chad",
            "Morocco",
            "Malta",
            "Mali",
            "North Africa",
            "Niger",
            "Mauretania"],

    "KWT": ["Kuwait"],

    "KSA": ["Bahrain", "Saudi Arabia"],

    "OPG": ["Oman",
            "Yemen",
            "Pakistan"],

    "ESG": ["Egypt",
            "East Mediterranean",
            "Sudan",
            "Jordan",
            "Lebanon"],

    "IRQ": ["Iraq"],

    "QTG": ["Qatar",
            "Iran"],

    "EMG": ["United Arab Emirates"],

    "AZT": ["Azerbaijan",
            "Turkmenistan",
            "Georgia"],

    "KZU": ["Kazakhstan",
            "Kyrgyzstan",
            "Tajikistan",
            "Uzbekistan"],

    "RUL": ["Russia Land",
            "Russian Federation",
            "Russia",
            "Belarus"],

    "ASG": ["Arctic & South Offshore",
            "Russia",
            "Russian Federation"],

    "SKG": ["Sakhalin",
            "Russian Federation",
            "Russia"],

    "APG": ["Australia",
            "New Zealand",
            "Papua New Guinea",
            "Timor-Leste",
            "Timor Leste",
            "Vanuatu",
            "Kiribati",
            "Norfolk Island"],

    "CHG": ["China",
            "Japan",
            "Hong Kong",
            "Korea",
            "Mongolia",
            "North Korea",
            "Taiwan",
            "Taiwan, Province of China",
            "South Korea",
            "Korea, Republic Of"],

    "EAG": ["Thailand",
            "Myanmar",
            "Singapore",
            "Malaysia",
            "Philippines",
            "Vietnam",
            "Brunei",
            "Cambodia",
            "Palau",
            "Laos"],

    "ING": ["Indonesia"],

    "INM": ["India",
            "Bangladesh",
            "Sri Lanka"]

    }

    AML =  {
            "ABC": ["Argentina",
                    "Bolivia",
                    "Chile",
                    "Paraguay"],

            "ECP": ["Ecuador",
                    "Colombia",
                    "Peru"],

            "CAL": ["O1C"],

            "USL": ["O1U"],

            "SEG-HQ" : ["OHZZ"]
    }








    all_df = pd.DataFrame()

    country_code1 = {k: v for k, v in country_code.items()}
    country_code = {v: k for k, v in country_code.items()}

    # Create a dictionary to store segment counts for each geounit
    summary_data = {"GeoUnit": [], "SubGeoUnit": [], "TST": [], "WL": [], "WS": [], "D&M": []}


    # Filter DataFrame based on the condition
    df_europe = df_europe[df_europe["Business Area"].isin(business_unit["items"])]
    df_houston = df_houston[df_houston["Business Area"].isin(business_unit["items"])]


    #   print(df_europe["Country Name"])


    exception_geo = ["NAO","CAL","USL","SEG-HQ"]

    geounits_list = [OAT, MENA, AML]

    # Define the output XML file path
    current_date = datetime.now().strftime("%Y%m%d")


    # initializing original dataframe

    exclusion_bank = pd.DataFrame()
    no_matches = pd.DataFrame()



    # Iterate over the list
    for geounits_dict, item in zip(geounits_list, ["OAT", "MENA", "AML"]):
        
        file_path_target = os.path.join(os.path.expanduser("~"), "Downloads", f"{item} IA Well Count Report {current_date}.xlsx")

        # Initialize ExcelWriter outside the loop
        with pd.ExcelWriter(file_path_target, engine='xlsxwriter') as excel_writer:

                # Initialize an empty DataFrame to store concatenated data for all countries
                # concatenated_df_all_countries = pd.DataFrame()


                geo_exp_countries_europe = pd.DataFrame()
                geo_exp_countries_houston = pd.DataFrame()

                europe_well_bank = pd.DataFrame()
                houston_well_bank = pd.DataFrame()

                exclusion_europe_bank = pd.DataFrame()
                exclusion_houston_bank = pd.DataFrame()

                for geounit, countries in geounits_dict.items():

                        logging.info(f"Processing {geounit}...")

                        
                        # well tab
                        df_europe_well_ori = df_europe_well
                        df_houston_well_ori = df_houston_well

                        # raw well data tab
                        df_europe_ori = df_europe
                        df_houston_ori = df_houston

                        # Filter df_europe based on country json items
                        df_europe_well_filtered = df_europe_well_ori[df_europe_well_ori["Country"].notna() &
                                                                df_europe_well_ori["Country"].str.contains('|'.join(countries))]
                                                        
                        df_houston_well_filtered = df_houston_well_ori[df_houston_well_ori["Country"].notna() &
                                                                df_houston_well_ori["Country"].str.contains('|'.join(countries))]
                        
                        # Filter rows where countries not detected
                        excluded_countries_europe = df_europe_well_ori.loc[
                                df_europe_well_ori["Country"].notna() & 
                                ~df_europe_well_ori["Country"].astype(str).str.contains('|'.join(countries), na=False),
                                "Country"
                                ].unique()

                        excluded_countries_houston = df_houston_well_ori.loc[
                                df_houston_well_ori["Country"].notna() & 
                                ~df_houston_well_ori["Country"].astype(str).str.contains('|'.join(countries), na=False),
                                "Country"
                                ].unique()

                        
                        # print("Excluded Countries in Europe:")
                        for country in excluded_countries_europe:
                                # print("-", country)
                                pass

                        # print("\nExcluded Countries in Houston:")
                        for country in excluded_countries_houston:
                                # print("-", country)
                                pass

                        
                        
                        # Create a regex pattern to match any of the items in `business_unit["items"]`
                        pattern = '|'.join(map(re.escape, business_unit["items"]))

                        # Filter for partial matches in the "Segment" column
                        df_europe_well_filtered = df_europe_well_filtered[df_europe_well_filtered["Segment"].str.contains(pattern, case=False, na=False)]
                        df_houston_well_filtered = df_houston_well_filtered[df_houston_well_filtered["Segment"].str.contains(pattern, case=False, na=False)]


                        # Map countries to country code
                        df_europe_well_filtered['Country Code'] = df_europe_well_filtered['Country'].map(country_code)
                        df_houston_well_filtered['Country Code'] = df_houston_well_filtered['Country'].map(country_code)  




                        # Get unique well names and country codes for Europe & Houston, removing empty or null values from WellName only
                        unique_well_names_europe = df_europe_well_filtered[['Segment','Country','Country Code', 'WellName']].drop_duplicates()

                        unique_well_names_europe = unique_well_names_europe[
                                unique_well_names_europe['Country'].notna() & (unique_well_names_europe['Country'] != '')]


                        unique_well_names_europe = unique_well_names_europe[
                                unique_well_names_europe['WellName'].notna() & 
                                (unique_well_names_europe['WellName'] != '') &
                                unique_well_names_europe['Country'].notna() & 
                                (unique_well_names_europe['Country'] != '')
                                ]

                        # unique_well_names_europe = unique_well_names_europe[unique_well_names_europe['WellName'].notna() & (unique_well_names_europe['WellName'] != '')]

                        unique_well_names_houston = df_houston_well_filtered[['Segment','Country','Country Code', 'WellName']].drop_duplicates()

                        unique_well_names_houston = unique_well_names_houston[
                                unique_well_names_houston['Country'].notna() & (unique_well_names_houston['Country'] != '')
                        ]

                        unique_well_names_houston = unique_well_names_houston[
                                unique_well_names_houston['WellName'].notna() & 
                                (unique_well_names_houston['WellName'] != '') &
                                unique_well_names_houston['Country'].notna() & 
                                (unique_well_names_houston['Country'] != '')
                                ]

                        # unique_well_names_houston = unique_well_names_houston[unique_well_names_houston['WellName'].notna() & (unique_well_names_houston['WellName'] != '')]


                        unique_well_names_europe['temp_well_name'] = (
                        unique_well_names_europe['WellName']
                        )

                        df_europe_well_all['temp_well_name'] = (
                        unique_well_names_europe['WellName']
                        )

                        unique_well_names_houston['temp_well_name'] = (
                        unique_well_names_houston['WellName']
                        )

                        df_houston_well_all['temp_well_name'] = (
                        unique_well_names_houston['WellName']
                        )
                        


                        df_europe_ori['temp_well_name'] = (
                        df_europe_ori['Well Name']
                        )

                        df_houston_ori['temp_well_name'] = (
                        df_houston_ori['Well Name']
                        )



                        geo_exp_countries_europe = pd.concat([geo_exp_countries_europe, unique_well_names_europe], ignore_index=True)
                        geo_exp_countries_houston = pd.concat([geo_exp_countries_houston, unique_well_names_houston], ignore_index=True)


                        # Perform the merge 
                        df_europe_ori_cleaned = df_europe_ori[df_europe_ori["temp_well_name"].astype(str).str.strip() != ""].dropna(subset=["temp_well_name"])
                        df_houston_ori_cleaned = df_houston_ori[df_houston_ori["temp_well_name"].astype(str).str.strip() != ""].dropna(subset=["temp_well_name"])

                        unique_well_names_europe_cleaned = unique_well_names_europe[unique_well_names_europe["temp_well_name"].astype(str).str.strip() != ""].dropna(subset=["temp_well_name"])
                        unique_well_names_houston_cleaned = unique_well_names_houston[unique_well_names_houston["temp_well_name"].astype(str).str.strip() != ""].dropna(subset=["temp_well_name"])

                        

                        merged_df_europe = pd.merge(
                                df_europe_ori_cleaned,
                                unique_well_names_europe_cleaned,
                                left_on=['temp_well_name', 'Business Area'],
                                right_on=['temp_well_name', 'Segment'],
                                how='inner'
                                )

                        merged_df_houston = pd.merge(
                                df_houston_ori_cleaned,
                                unique_well_names_houston_cleaned,
                                left_on=['temp_well_name', 'Business Area'],
                                right_on=['temp_well_name', 'Segment'],
                                how='inner'
                                )

                        
                        

                        # Check for wells that does not exist in well tab but exist in raw data to be considered

                        # df_europe_ori_cleaned = df_europe_ori[df_europe_ori["temp_well_name"].astype(str).str.strip() != ""].dropna(subset=["temp_well_name"])
                        # unique_well_names_europe_cleaned = unique_well_names_europe[unique_well_names_europe["temp_well_name"].astype(str).str.strip() != ""].dropna(subset=["temp_well_name"])

                        # Clean and filter 'df_europe_ori' to exclude well names that exist in 'unique_well_names_europe'
                        df_europe_ori_cleaned = df_europe_ori[
                                df_europe_ori["temp_well_name"].astype(str).str.strip() != ""  # Exclude blank/empty well names
                                ].dropna(subset=["temp_well_name"])  # Remove NaN values

                        # Exclude well names that exist in 'unique_well_names_europe['temp_well_name']'
                        df_europe_ori_cleaned = df_europe_ori_cleaned[~df_europe_ori_cleaned["temp_well_name"].isin(df_europe_well_all["temp_well_name"])]

                        
                        # Clean 'unique_well_names_europe' by removing blank or NaN values
                        unique_well_names_europe_cleaned = df_europe_well_all[
                                df_europe_well_all["temp_well_name"].astype(str).str.strip() != ""
                                ].dropna(subset=["temp_well_name"])


                        # Perform the merge
                        merged_df_europe_excluded_wells = pd.merge(
                                df_europe_ori_cleaned, 
                                unique_well_names_europe_cleaned, 
                                on='temp_well_name', 
                                how='left', 
                                indicator=True
                                ).query("_merge == 'left_only'").drop(columns=['_merge'])

                        
                        # merged_df_europe_excluded_wells.to_excel(fr"C:\Users\ZHamid2\Downloads\merged1 - {geounit}.xlsx")
                        

                        # df_houston_ori_cleaned = df_houston_ori[df_houston_ori["temp_well_name"].astype(str).str.strip() != ""].dropna(subset=["temp_well_name"])
                        # unique_well_names_houston_cleaned = unique_well_names_houston[unique_well_names_houston["temp_well_name"].astype(str).str.strip() != ""].dropna(subset=["temp_well_name"])

                        # Clean and filter 'df_houston_ori' to exclude well names that exist in 'unique_well_names_houston'
                        df_houston_ori_cleaned = df_houston_ori[
                                df_houston_ori["temp_well_name"].astype(str).str.strip() != ""  # Exclude blank/empty well names
                                ].dropna(subset=["temp_well_name"])  # Remove NaN values
                        

                        # Exclude well names that exist in 'unique_well_names_houston['temp_well_name']'
                        df_houston_ori_cleaned = df_houston_ori_cleaned[~df_houston_ori_cleaned["temp_well_name"].isin(df_houston_well_all["temp_well_name"])]


                        # Clean 'unique_well_names_houston' by removing blank or NaN values
                        unique_well_names_houston_cleaned = df_houston_well_all[
                                df_houston_well_all["temp_well_name"].astype(str).str.strip() != ""
                                ].dropna(subset=["temp_well_name"])


                        # Perform the merge
                        merged_df_houston_excluded_wells = pd.merge(
                                df_houston_ori_cleaned, 
                                unique_well_names_houston_cleaned, 
                                on='temp_well_name', 
                                how='left', 
                                indicator=True
                                ).query("_merge == 'left_only'").drop(columns=['_merge'])
                        
                        
                        merged_df_europe_excluded_wells["Country Name"] = merged_df_europe_excluded_wells["Assigned Country"].map(country_code1)
                        merged_df_houston_excluded_wells["Country Name"] = merged_df_houston_excluded_wells["Assigned Country"].map(country_code1)

                        # Append to the master exclusion_bank
                        exclusion_bank = pd.concat(
                                [exclusion_bank, merged_df_europe_excluded_wells, merged_df_houston_excluded_wells],
                                ignore_index=True
                                )
                        
                        # Filter Europe excluded wells based on the "Country Name" column
                        merged_df_europe_excluded_wells = merged_df_europe_excluded_wells[
                                merged_df_europe_excluded_wells["Country Name"].isin(countries)
                                ]

                        # Filter Houston excluded wells based on the "Country Name" column
                        merged_df_houston_excluded_wells = merged_df_houston_excluded_wells[
                                merged_df_houston_excluded_wells["Country Name"].isin(countries)
                                ]

                        


                        if geounit not in exception_geo:
                                europe_well_bank = pd.concat([europe_well_bank, merged_df_europe['temp_well_name']], ignore_index=True)
                                houston_well_bank = pd.concat([houston_well_bank, merged_df_houston['temp_well_name']], ignore_index=True)

                                


                        if geounit in exception_geo:

                                # df_europe_ori1 = df_europe_ori[df_europe_ori["Assigned Country"].isin(["US", "CA"])]
                                # df_houston_ori1 = df_houston_ori[df_houston_ori["Assigned Country"].isin(["US", "CA"])]

                                


                                # Perform the merge using the temporary lowercase and space-removed columns
                                merged_df_europe = pd.merge(df_europe_ori, unique_well_names_europe, left_on='temp_well_name', right_on='temp_well_name', how='inner')
                                merged_df_houston = pd.merge(df_houston_ori, unique_well_names_houston, left_on='temp_well_name', right_on='temp_well_name', how='inner')

                                # Check for wells that does not exist in well tab but exist in raw data to be considered
                                merged_df_europe_excluded_wells = pd.merge(df_europe_ori, unique_well_names_europe, 
                                                on='temp_well_name', 
                                                how='left', 
                                                indicator=True).query("_merge == 'left_only'").drop(columns=['_merge'])
                                
                                # merged_df_europe_excluded_wells.to_excel(fr"C:\Users\ZHamid2\Downloads\merged1 - {geounit}.xlsx")
                                
                                
                                merged_df_houston_excluded_wells = pd.merge(df_houston_ori, unique_well_names_houston, 
                                                on='temp_well_name', 
                                                how='left', 
                                                indicator=True).query("_merge == 'left_only'").drop(columns=['_merge'])
                                
                                merged_df_europe_excluded_wells["Country Name"] = merged_df_europe_excluded_wells["Assigned Country"].map(country_code1)
                                merged_df_houston_excluded_wells["Country Name"] = merged_df_houston_excluded_wells["Assigned Country"].map(country_code1)
                                
                                # Filter Europe excluded wells based on the "Country Name" column
                                merged_df_europe_excluded_wells = merged_df_europe_excluded_wells[
                                        merged_df_europe_excluded_wells["Country Name"].isin(countries)
                                        ]

                                # Filter Houston excluded wells based on the "Country Name" column
                                merged_df_houston_excluded_wells = merged_df_houston_excluded_wells[
                                                merged_df_houston_excluded_wells["Country Name"].isin(countries)
                                                ]
                                
                        
                                


                        # # Merging with 'indicator' to identify non-matched rows
                        # merged_df_europe_with_indicator = pd.merge(df_europe_ori, unique_well_names_europe, on='temp_well_name', how='outer', indicator=True)
                        # merged_df_houston_with_indicator = pd.merge(df_houston_ori, unique_well_names_houston, on='temp_well_name', how='outer', indicator=True)

                        # # Extracting non-matched rows (only in the left DataFrame or right DataFrame)
                        # non_matched_europe = merged_df_europe_with_indicator[merged_df_europe_with_indicator['_merge'] != 'both']
                        # non_matched_houston = merged_df_houston_with_indicator[merged_df_houston_with_indicator['_merge'] != 'both']

                        # Output non-matched wellname for troubleshooting
                        # non_matched_df = pd.concat([non_matched_europe, non_matched_houston], ignore_index=True)
                        # non_matched_df.to_excel(excel_writer, sheet_name=geounit, index=False)

                        # # Dropping the '_merge' column for a cleaner output, if desired
                        # non_matched_europe = non_matched_europe.drop(columns=['_merge'])
                        # non_matched_houston = non_matched_houston.drop(columns=['_merge'])


                        # Drop the temporary columns after the merge
                        # merged_df_houston = merged_df_houston.drop(columns=[_df_europe = merged_df_europe.drop(columns=['temp_well_name'])
                        # merged['temp_well_name'])

                        

                        if geounit not in exception_geo:
                        
                                merged_df_europe["Assigned Country"] = merged_df_europe["Country Code"]
                                merged_df_houston["Assigned Country"] = merged_df_houston["Country Code"]

                                # Map "Assigned Country" code to country name
                                merged_df_europe["Country Name"] = merged_df_europe["Assigned Country"].map(country_code1)
                                merged_df_houston["Country Name"] = merged_df_houston["Assigned Country"].map(country_code1)

                                

                                
                                # print("zahid")
                                # print(merged_df_europe_excluded_wells)

                                # merged_df_europe_excluded_wells.rename(columns={"Country Code": "Assigned Country"}, inplace=True)
                                # merged_df_houston_excluded_wells.rename(columns={"Country Code": "Assigned Country"}, inplace=True)



                        # if geounit not in ["CAL","USL","SEG-HQ"]:
                        
                        # merged_df_europe = merged_df_europe[~merged_df_europe["Geomarket"].str.contains("OHZZ|O1C|O1U", na=False)]
                        # merged_df_houston = merged_df_houston[~merged_df_houston["Geomarket"].str.contains("OHZZ|O1C|O1U", na=False)]


                        # Rules to differentiate Papua New Guinea code assignment

                                if geounit == 'NAW':

                                        merged_df_europe = merged_df_europe[merged_df_europe["Country Code"] != "PG"]
                                        merged_df_europe_excluded_wells = merged_df_europe_excluded_wells[merged_df_europe_excluded_wells["Country Code"] != "PG"]

                                        merged_df_houston = merged_df_houston[merged_df_houston["Country Code"] != "PG"]
                                        merged_df_houston_excluded_wells = merged_df_houston_excluded_wells[merged_df_houston_excluded_wells["Country Code"] != "PG"]


                                # Rules to differentiate Niger and Nigeria code assignment

                                if geounit == 'NAF':
                                        merged_df_europe = merged_df_europe[merged_df_europe["Country Code"] != "NG"]
                                        merged_df_europe_excluded_wells = merged_df_europe_excluded_wells[merged_df_europe_excluded_wells["Country Code"] != "NG"]

                                        merged_df_houston = merged_df_houston[merged_df_houston["Country Code"] != "NG"]
                                        merged_df_houston_excluded_wells = merged_df_houston_excluded_wells[merged_df_houston_excluded_wells["Country Code"] != "NG"]

                                if geounit == 'NAW':
                                        merged_df_europe = merged_df_europe[merged_df_europe["Country Code"] != "NE"]
                                        merged_df_europe_excluded_wells = merged_df_europe_excluded_wells[merged_df_europe_excluded_wells["Country Code"] != "NE"]

                                        merged_df_houston = merged_df_houston[merged_df_houston["Country Code"] != "NE"]
                                        merged_df_houston_excluded_wells = merged_df_houston_excluded_wells[merged_df_houston_excluded_wells["Country Code"] != "NE"]

                                
                                


                        exclusion_europe_bank = pd.concat([exclusion_europe_bank, merged_df_europe_excluded_wells], ignore_index=True)
                        exclusion_houston_bank = pd.concat([exclusion_houston_bank, merged_df_houston_excluded_wells], ignore_index=True)



                        # merged_df_europe = merged_df_europe.drop(columns=["Country Code","WellName"])
                        # merged_df_houston = merged_df_houston.drop(columns=["Country Code","WellName"])

                        
                        # print("hamidi")
                        # print(merged_df_europe_excluded_wells.columns)
                        # merged_df_europe_excluded_wells = merged_df_europe_excluded_wells.drop(columns=["Country Code","WellName"])
                        # merged_df_houston_excluded_wells = merged_df_houston_excluded_wells.drop(columns=["Country Code","WellName"])


                        

                        # Concatenate the two DataFrames
                        concatenated_df_included_wells = pd.concat([merged_df_europe, merged_df_houston], ignore_index=True)


                        # concatenated_df_included_wells = concatenated_df_included_wells[
                        #         concatenated_df_included_wells["WellName"].astype(str).str.strip() != ""  # Remove blank/empty values
                        #         ].dropna(subset=["WellName"])  # Remove NaN values


                        concatenated_df_excluded_wells = pd.concat([merged_df_europe_excluded_wells, merged_df_houston_excluded_wells], ignore_index=True)
                        # concatenated_df_excluded_wells["WellName"] = "zahid"

                        concatenated_df_excluded_wells = concatenated_df_excluded_wells[
                                ~concatenated_df_excluded_wells["temp_well_name"].isin(df_houston_well_all["WellName"]) &
                                ~concatenated_df_excluded_wells["temp_well_name"].isin(df_europe_well_all["WellName"])
                                ]
                        

                        concatenated_df = pd.concat([concatenated_df_included_wells, concatenated_df_excluded_wells], ignore_index=True)

                        # if geounit in exception_geo:
                        #       print(geounit)
                        #       print(concatenated_df.columns)
                        #       concatenated_df = concatenated_df[concatenated_df["Assigned Country"].isin(["US", "CA"])]
                        #       print(concatenated_df)
                                

                        

                        # concatenated_df = concatenated_df[
                        #         ~((concatenated_df["WellName"].astype(str).str.strip() == "") & 
                        #         (concatenated_df["Mark"].astype(str).str.strip() == ""))
                        #         ].dropna(subset=["WellName"])  # Remove NaN values in WellName




                        # concatenated_df = concatenated_df[
                        #         concatenated_df["WellName"].astype(str).str.strip() != ""  # Remove blank/empty values
                        #         ].dropna(subset=["WellName"])  # Remove NaN values
                        

                        # # Define a function to apply row colors
                        # def highlight_rows(row):
                        #         if row.name in concatenated_df_included_wells.index:
                        #                 return ['background-color: green'] * len(row)
                        #         elif row.name in concatenated_df_excluded_wells.index:
                        #                 return ['background-color: yellow'] * len(row)
                        #         else:
                        #                 return [''] * len(row)

                        # Apply the function to the concatenated DataFrame
                        # concatenated_df = concatenated_df.style.apply(highlight_rows, axis=1)


                        

                        





                        # concatenated_df = pd.concat([merged_df_europe, merged_df_houston], ignore_index=True)
                        # Count unique wells for each segment using str.contains

                        # unique_wells_tst = concatenated_df[concatenated_df["Business Area"].str.contains('|'.join(segments["TST"]))]["temp_well_name"].nunique()
                        # unique_wells_wl = concatenated_df[concatenated_df["Business Area"].str.contains('|'.join(segments["WL"]))]["temp_well_name"].nunique()
                        # unique_wells_ws = concatenated_df[concatenated_df["Business Area"].str.contains('|'.join(segments["WS"]))]["temp_well_name"].nunique()
                        # unique_wells_dm = concatenated_df[concatenated_df["Business Area"].str.contains('|'.join(segments["D&M"]))]["temp_well_name"].nunique()

                        # # Append counts to summary_data
                        # summary_data["GeoUnit"].append(geounit)
                        # summary_data["SubGeoUnit"].append("")  # SubGeoUnit is not specified in the question
                        # summary_data["TST"].append(unique_wells_tst)
                        # summary_data["WL"].append(unique_wells_wl)
                        # summary_data["WS"].append(unique_wells_ws)
                        # summary_data["D&M"].append(unique_wells_dm)
                        

                        # Saves into excel
                        # styled_df.to_excel(excel_writer, sheet_name=geounit, index=False)
                        concatenated_df.to_excel(excel_writer, sheet_name=geounit, index=False)
                        # concatenated_df_excluded_wells.to_excel(fr"C:\Users\ZHamid2\Downloads\{item}-exclusion.xlsx", sheet_name=geounit, index=False)

                        # print("Here2")

                        # print(df_europe_well_all)
                        # print(df_houston_well_all)

                        if geounit in exception_geo:

                                concatenated_exp = pd.DataFrame()


                                # Perform the merge using the temporary lowercase and space-removed columns
                                # merged_df_europe2 = pd.merge(df_europe_ori, unique_well_names_europe, left_on='temp_well_name', right_on='temp_well_name', how='inner')
                                # merged_df_houston2 = pd.merge(df_houston_ori, unique_well_names_houston, left_on='temp_well_name', right_on='temp_well_name', how='inner')

                                df_houston_well_all["temp_well_name"] = df_houston_well_all["WellName"]
                                df_europe_well_all["temp_well_name"] = df_europe_well_all["WellName"]

                                df_houston_ori['temp_well_name'] = df_houston_ori['temp_well_name'].astype(str)
                                df_houston_well_all['temp_well_name'] = df_houston_well_all['temp_well_name'].astype(str)

                                df_europe_ori['temp_well_name'] = df_europe_ori['temp_well_name'].astype(str)
                                df_europe_well_all['temp_well_name'] = df_europe_well_all['temp_well_name'].astype(str)




                                merged_df_houston2 = pd.merge(
                                        df_houston_ori,
                                        df_houston_well_all,
                                        on='temp_well_name',
                                        how='outer'
                                        )
                                
                                merged_df_europe2 = pd.merge(
                                        df_europe_ori,
                                        df_europe_well_all,
                                        on='temp_well_name',
                                        how='outer'
                                        )
                                
                                # print(merged_df_houston2)
                                # print(merged_df_europe2)
                                
                                
                                
                                # Map "Assigned Country" code to country name
                                merged_df_europe2["Country Code"] = merged_df_europe2["Country"].map(country_code)
                                merged_df_houston2["Country Code"] = merged_df_houston2["Country"].map(country_code)
                                
                                merged_df_europe2["Assigned Country"] = np.where(
                                        merged_df_europe2["Country Code"].notnull() & (merged_df_europe2["Country Code"] != ''),
                                        merged_df_europe2["Country Code"],
                                        merged_df_europe2["Assigned Country"]  # preserve existing values if condition not met
                                        )

                                merged_df_houston2["Assigned Country"] = np.where(
                                        merged_df_houston2["Country Code"].notnull() & (merged_df_houston2["Country Code"] != ''),
                                        merged_df_houston2["Country Code"],
                                        merged_df_houston2["Assigned Country"]
                                        )

                                # Map "Assigned Country" code to country name
                                merged_df_europe2["Country Name"] = merged_df_europe2["Assigned Country"].map(country_code1)
                                merged_df_houston2["Country Name"] = merged_df_houston2["Assigned Country"].map(country_code1)


                                df_europe_ori = merged_df_europe2[merged_df_europe2["Assigned Country"].isin(["US", "CA"])]

                                df_houston_ori = merged_df_houston2[merged_df_houston2["Assigned Country"].isin(["US", "CA"])]

                                # print(merged_df_houston2["Assigned Country"].notnull().sum())
                                # print(merged_df_europe2["Assigned Country"].notnull().sum())



                                # df_europe_ori = df_europe_ori[df_europe_ori["Assigned Country"].isin(["US", "CA"])]

                                # df_houston_ori = df_houston_ori[df_houston_ori["Assigned Country"].isin(["US", "CA"])]



                                # Create a regex pattern to match any of the items in `business_unit["items"]`
                                # pattern = '|'.join(map(re.escape, countries))

                                # Create a regex pattern to match only these country codes, but only if they appear after the first dash
                                pattern = r"(?<=-)(?:" + "|".join(map(re.escape, countries)) + r")"

                                # Filter `df_europe_well_filtered` for partial matches in the "Segment" column
                                df_europe_exp = df_europe_ori[df_europe_ori["Geomarket"].str.contains(pattern, case=False, na=False)]
                                df_houston_exp = df_houston_ori[df_houston_ori["Geomarket"].str.contains(pattern, case=False, na=False)]



                                df_europe_exp_exclusion = merged_df_europe2[(~merged_df_europe2["Geomarket"].str.contains(r"OHZZ|O1U|O1C|O2|L2CZ", na=False))]
                                df_houston_exp_exclusion = merged_df_houston2[~merged_df_houston2["Geomarket"].str.contains(r"OHZZ|O1U|O1C|O2|L2CZ", na=False)]




                                if geounit == "NAO":

                                        # df_europe_exp2 = df_europe_ori[
                                        #         (df_europe_ori["Assigned Country"].isin(["US", "CA"])) &
                                        #         df_europe_ori["Org Name"].str.contains(r"\bNAL\b", case=True, na=False) &
                                        #         (~df_europe_ori["Geomarket"].str.contains(r"OHZZ|O1U|O1C|O2|L2CZ", na=False))
                                        #         ]

                                        
                                        # df_houston_exp2 = df_houston_ori[
                                        #         (df_houston_ori["Assigned Country"].isin(["US", "CA"])) &
                                        #         df_houston_ori["Org Name"].str.contains(r"\bNAL\b", case=True, na=False) &
                                        #         (~df_houston_ori["Geomarket"].str.contains(r"OHZZ|O1U|O1C|O2|L2CZ", na=False))
                                        #         ]

                                        # Define the original filters
                                        filter_condition = (
                                                (df_europe_ori["Assigned Country"].isin(["US", "CA"])) &
                                                df_europe_ori["Org Name"].str.contains(r"\bNAL\b", case=True, na=False) &
                                                (~df_europe_ori["Geomarket"].str.contains(r"OHZZ|O1U|O1C|O2|L2CZ", na=False))
                                                )
                                

                                        # Europe matching and not matching
                                        df_europe_exp2 = df_europe_ori[filter_condition]
                                        df_europe_no_match = df_europe_exp_exclusion

                                        # Apply the same logic to Houston
                                        filter_condition_houston = (
                                                (df_houston_ori["Assigned Country"].isin(["US", "CA"])) &
                                                df_houston_ori["Org Name"].str.contains(r"\bNAL\b", case=True, na=False) &
                                                (~df_houston_ori["Geomarket"].str.contains(r"OHZZ|O1U|O1C|O2|L2CZ", na=False))
                                                )


                                        df_houston_exp2 = df_houston_ori[filter_condition_houston]
                                        df_houston_no_match = df_houston_exp_exclusion

                                        # Combine both into a single no_matches_found DataFrame
                                        no_matches_found = pd.concat([df_europe_no_match, df_houston_no_match], ignore_index=True)

                                        # Append the combined "no match" data
                                        no_matches = pd.concat([no_matches, no_matches_found], ignore_index=True)



                                concatenated_exp = pd.concat([concatenated_exp, df_europe_exp], ignore_index=True)
                                concatenated_exp = pd.concat([concatenated_exp, df_houston_exp], ignore_index=True)

                                if geounit == "NAO":

                                        concatenated_exp = pd.concat([concatenated_exp, df_europe_exp2], ignore_index=True)
                                        concatenated_exp = pd.concat([concatenated_exp, df_houston_exp2], ignore_index=True)



                                # # Count unique wells for each segment using str.contains
                                # unique_wells_tst_eu = df_europe_exp[
                                
                                # df_europe_exp["Business Area"].str.contains(r'\b(' + '|'.join(map(re.escape, segments["TST"])) + r')\b')
                                # ]["temp_well_name"].nunique()

                                # unique_wells_wl_eu = df_europe_exp[
                                # df_europe_exp["Business Area"].str.contains(r'\b(' + '|'.join(map(re.escape, segments["WL"])) + r')\b')
                                # ]["temp_well_name"].nunique()

                                # unique_wells_ws_eu = df_europe_exp[
                                # df_europe_exp["Business Area"].str.contains(r'\b(' + '|'.join(map(re.escape, segments["WS"])) + r')\b')
                                # ]["temp_well_name"].nunique()

                                # unique_wells_dm_eu = df_europe_exp[
                                # df_europe_exp["Business Area"].str.contains(r'\b(' + '|'.join(map(re.escape, segments["D&M"])) + r')\b')
                                #         ]["temp_well_name"].nunique()


                                # # Count unique wells for each segment using str.contains
                                # unique_wells_tst_hou = df_houston_exp[
                                # df_houston_exp["Business Area"].str.contains(r'\b(' + '|'.join(map(re.escape, segments["TST"])) + r')\b')
                                # ]["temp_well_name"].nunique()

                                # unique_wells_wl_hou = df_houston_exp[
                                # df_houston_exp["Business Area"].str.contains(r'\b(' + '|'.join(map(re.escape, segments["WL"])) + r')\b')
                                # ]["temp_well_name"].nunique()

                                # unique_wells_ws_hou = df_houston_exp[
                                # df_houston_exp["Business Area"].str.contains(r'\b(' + '|'.join(map(re.escape, segments["WS"])) + r')\b')
                                # ]["temp_well_name"].nunique()

                                # unique_wells_dm_hou = df_houston_exp[
                                # df_houston_exp["Business Area"].str.contains(r'\b(' + '|'.join(map(re.escape, segments["D&M"])) + r')\b')
                                # ]["temp_well_name"].nunique()

                                
                                # unique_wells_tst = unique_wells_tst_eu + unique_wells_tst_hou
                                # unique_wells_wl = unique_wells_wl_eu + unique_wells_wl_hou
                                # unique_wells_ws = unique_wells_ws_eu + unique_wells_ws_hou
                                # unique_wells_dm = unique_wells_dm_eu + unique_wells_dm_hou



                                # # Check and append or add counts to summary_data
                                # if geounit in summary_data["GeoUnit"]:
                                #         index = summary_data["GeoUnit"].index(geounit)  # Find the index where this GeoUnit already exists

                                        
                                #         # Add to the existing values for TST, WL, WS, D&M
                                #         summary_data["TST"][index] += unique_wells_tst
                                #         summary_data["WL"][index] += unique_wells_wl
                                #         summary_data["WS"][index] += unique_wells_ws
                                #         summary_data["D&M"][index] += unique_wells_dm
                                # else:

                                #         # If GeoUnit doesn't exist, append new values

                                #         # print(geounit)
                                #         # print(unique_wells_tst)
                                #         # print(unique_wells_wl)
                                #         # print(unique_wells_ws)
                                #         # print(unique_wells_dm)

                                #         summary_data["GeoUnit"].append(geounit)
                                #         summary_data["SubGeoUnit"].append("")  # SubGeoUnit is not specified
                                #         summary_data["TST"].append(unique_wells_tst)
                                #         summary_data["WL"].append(unique_wells_wl)
                                #         summary_data["WS"].append(unique_wells_ws)
                                #         summary_data["D&M"].append(unique_wells_dm)

                                
                                


                                concatenated_exp.to_excel(excel_writer, sheet_name=geounit, index=False)
                                # no_matches.to_excel(excel_writer, sheet_name="exclusion rows", index=False)




                        else:


                                        
                                concatenated_exp = pd.DataFrame()

                                df_europe_exp = df_europe_ori
                                df_houston_exp = df_houston_ori



                                # Create a regex pattern to match any of the items in `business_unit["items"]`
                                pattern = '|'.join(map(re.escape, countries))

                                # Filter `df_europe_well_filtered` for partial matches in the "Segment" column
                                df_europe_exp = df_europe_ori[df_europe_ori["Geomarket"].str.contains(pattern, case=False, na=False)]
                                df_houston_exp = df_houston_ori[df_houston_ori["Geomarket"].str.contains(pattern, case=False, na=False)]

                                if geounit == 'CAL':
                                        df_europe_exp = df_europe_exp[df_europe_exp["Assigned Country"] == 'CA']
                                        df_houston_exp = df_houston_exp[df_houston_exp["Assigned Country"] == 'CA']

                                elif geounit == 'USL':
                                        df_europe_exp = df_europe_exp[df_europe_exp["Assigned Country"] == 'US']
                                        df_houston_exp = df_houston_exp[df_houston_exp["Assigned Country"] == 'US']

                                

                                

                                
                                
                                # df_europe_exp = df_europe_ori[df_europe_ori["Geomarket"].notna() &
                                #       df_europe_ori["Geomarket"].str.contains(r'\b(' + '|'.join(countries) + r')(?=\W|$)', regex=True)]

                                

                                # df_europe_exp = df_europe_exp[df_europe_exp["Well Name"].notna()]

                                

                                



                                # df_houston_exp = df_houston_ori[df_houston_ori["Geomarket"].notna() &
                                #       df_houston_ori["Geomarket"].str.contains(r'\b(' + '|'.join(countries) + r')\b', regex=True)]
                                
                                # df_houston_exp = df_houston_exp[df_houston_exp["Well Name"].notna()]

                                

                                

                                
                                # # Filter df_europe based on country json items
                                # df_europe_well_filtered = df_europe_well_ori[df_europe_well_ori["Country"].notna() &
                                #                                         df_europe_well_ori["Country"].str.contains('|'.join(countries))]


                                # df_houston_well_filtered = df_houston_well_ori[df_houston_well_ori["Country"].notna() &
                                #                                         df_houston_well_ori["Country"].str.contains('|'.join(countries))]
                                
                                
                                
                                # # Create a regex pattern to match any of the items in `business_unit["items"]`
                                # pattern = '|'.join(map(re.escape, business_unit["items"]))

                                # # Filter `df_europe_well_filtered` for partial matches in the "Segment" column
                                # df_europe_well_filtered = df_europe_well_filtered[df_europe_well_filtered["Segment"].str.contains(pattern, case=False, na=False)]
                                # df_houston_well_filtered = df_houston_well_filtered[df_houston_well_filtered["Segment"].str.contains(pattern, case=False, na=False)]

                                # # Filter only accepted business units and map countries to country code
                                # # df_europe_well_filtered = df_europe_well_filtered[df_europe_well_filtered["Segment"].isin(business_unit["items"])] 
                                # df_europe_well_filtered['Country Code'] = df_europe_well_filtered['Country'].map(country_code)

                                # # df_houston_well_filtered = df_houston_well_filtered[df_houston_well_filtered["Segment"].isin(business_unit["items"])] 
                                # df_houston_well_filtered['Country Code'] = df_houston_well_filtered['Country'].map(country_code)


                                # # Get unique well names and country codes for Europe & Houston, removing empty or null values from WellName only
                                # unique_well_names_europe = df_europe_well_filtered[['Country Code', 'WellName']].drop_duplicates()
                                # unique_well_names_europe = unique_well_names_europe[unique_well_names_europe['WellName'].notna() & (unique_well_names_europe['WellName'] != '')]

                                # unique_well_names_houston = df_houston_well_filtered[['Country Code', 'WellName']].drop_duplicates()
                                # unique_well_names_houston = unique_well_names_houston[unique_well_names_houston['WellName'].notna() & (unique_well_names_houston['WellName'] != '')]



                                # unique_well_names_europe['temp_well_name'] = (
                                # unique_well_names_europe['WellName']
                                # .str.lower()
                                # )

                                # unique_well_names_houston['temp_well_name'] = (
                                # unique_well_names_houston['WellName']
                                # .str.lower()
                                # )

                                # df_europe_exp['temp_well_name'] = (
                                # df_europe_exp['Well Name']
                                # .str.lower()
                                # )

                                # df_houston_exp['temp_well_name'] = (
                                # df_houston_exp['Well Name']
                                # .str.lower()
                                # )

                                

                                


                        #         # Perform the merge using the temporary lowercase and space-removed columns
                        #         df_europe_exp = pd.merge(df_europe_exp, geo_exp_countries_europe, left_on='temp_well_name', right_on='temp_well_name', how='inner')
                        #         df_houston_exp = pd.merge(df_houston_exp, geo_exp_countries_houston, left_on='temp_well_name', right_on='temp_well_name', how='inner')

                                

                                
                        #         concatenated_exp = pd.concat([concatenated_exp, df_europe_exp], ignore_index=True)
                        #         concatenated_exp = pd.concat([concatenated_exp, df_houston_exp], ignore_index=True)
                                



                                # # Count unique wells for each segment using str.contains
                                # unique_wells_tst_eu = df_europe_exp[
                                
                                # df_europe_exp["Business Area"].str.extract(r'\b(' + '|'.join(map(re.escape, segments["TST"])) + r')\b')
                                # ]["temp_well_name"].nunique()

                                # unique_wells_wl_eu = df_europe_exp[
                                # df_europe_exp["Business Area"].str.extract(r'\b(' + '|'.join(map(re.escape, segments["WL"])) + r')\b')
                                # ]["temp_well_name"].nunique()

                                # unique_wells_ws_eu = df_europe_exp[
                                # df_europe_exp["Business Area"].str.extract(r'\b(' + '|'.join(map(re.escape, segments["WS"])) + r')\b')
                                # ]["temp_well_name"].nunique()

                                # unique_wells_dm_eu = df_europe_exp[
                                # df_europe_exp["Business Area"].str.extract(r'\b(' + '|'.join(map(re.escape, segments["D&M"])) + r')\b')
                                #         ]["temp_well_name"].nunique()


                                # # Count unique wells for each segment using str.contains
                                # unique_wells_tst_hou = df_houston_exp[
                                # df_houston_exp["Business Area"].str.extract(r'\b(' + '|'.join(map(re.escape, segments["TST"])) + r')\b')
                                # ]["temp_well_name"].nunique()

                                # unique_wells_wl_hou = df_houston_exp[
                                # df_houston_exp["Business Area"].str.extract(r'\b(' + '|'.join(map(re.escape, segments["WL"])) + r')\b')
                                # ]["temp_well_name"].nunique()

                                # unique_wells_ws_hou = df_houston_exp[
                                # df_houston_exp["Business Area"].str.extract(r'\b(' + '|'.join(map(re.escape, segments["WS"])) + r')\b')
                                # ]["temp_well_name"].nunique()

                                # unique_wells_dm_hou = df_houston_exp[
                                # df_houston_exp["Business Area"].str.extract(r'\b(' + '|'.join(map(re.escape, segments["D&M"])) + r')\b')
                                # ]["temp_well_name"].nunique()

                                
                                # unique_wells_tst = unique_wells_tst_eu + unique_wells_tst_hou
                                # unique_wells_wl = unique_wells_wl_eu + unique_wells_wl_hou
                                # unique_wells_ws = unique_wells_ws_eu + unique_wells_ws_hou
                                # unique_wells_dm = unique_wells_dm_eu + unique_wells_dm_hou



                                # # Check and append or add counts to summary_data
                                # if geounit in summary_data["GeoUnit"]:
                                #         index = summary_data["GeoUnit"].index(geounit)  # Find the index where this GeoUnit already exists
                                        
                                #         # Add to the existing values for TST, WL, WS, D&M
                                #         summary_data["TST"][index] += unique_wells_tst
                                #         summary_data["WL"][index] += unique_wells_wl
                                #         summary_data["WS"][index] += unique_wells_ws
                                #         summary_data["D&M"][index] += unique_wells_dm
                                # else:
                                #         # If GeoUnit doesn't exist, append new values
                                #         summary_data["GeoUnit"].append(geounit)
                                #         summary_data["SubGeoUnit"].append("")  # SubGeoUnit is not specified
                                #         summary_data["TST"].append(unique_wells_tst)
                                #         summary_data["WL"].append(unique_wells_wl)
                                #         summary_data["WS"].append(unique_wells_ws)
                                #         summary_data["D&M"].append(unique_wells_dm)


                                concatenated_exp.to_excel(excel_writer, sheet_name=geounit, index=False)
                                

                                # # Count unique wells for each country
                                # unique_wells_aml_abc_hou = df_houston_exp[df_houston_exp["Assigned Country"].str.contains('|'.join(AML["ABC"]))]["Well Name"].nunique()
                                # unique_wells_aml_cal_hou = df_houston_exp[df_houston_exp["Assigned Country"].str.contains('|'.join(AML["CAL"]))]["Well Name"].nunique()
                                # unique_wells_aml_ecp_hou = df_houston_exp[df_houston_exp["Assigned Country"].str.contains('|'.join(AML["ECP"]))]["Well Name"].nunique()
                                # unique_wells_aml_usl_hou = df_houston_exp[df_houston_exp["Assigned Country"].str.contains('|'.join(AML["USL"]))]["Well Name"].nunique()
                                # unique_wells_aml_seghq_hou = df_houston_exp[df_houston_exp["Assigned Country"].str.contains('|'.join(AML["SEG-HQ"]))]["Well Name"].nunique()




                                # Saves into excel
                                # st.write(geounits_dict.keys)

                        # print(f"Well count 1: {geounit}")
                        # print(f"TST - {unique_wells_tst}")
                        # print(f"WL - {unique_wells_wl}")
                        # print(f"WS - {unique_wells_ws}")
                        # print(f"DNM - {unique_wells_dm}")

                        logging.info(f"Done processing {geounit}...")      


                # Concatenate summary data and save it to a new sheet named "SUMMARY"



                # if item == "AML":     
                #         summary_df = pd.DataFrame(summary_data)
                #         summary_df = summary_df[summary_df['GeoUnit'].isin(["ABC", "CAL", "ECP", "USL", "SEG-HQ"])]

                #         # Calculate the sum of each column
                #         sum_row = summary_df[['TST', 'WL', 'WS', 'D&M']].sum().to_frame().T
                #         sum_row['GeoUnit'] = 'Total'

                #         # Append the sum as a new row to the DataFrame
                #         summary_df = pd.concat([summary_df, sum_row], ignore_index=True)

                # elif item == "OAT":     
                #         summary_df = pd.DataFrame(summary_data)
                #         summary_df = summary_df[summary_df['GeoUnit'].isin(["ACE", "EUR", "SCA", "NAW", "BRZ", "GTC", "MCA", "NAO"])]

                #         # Calculate the sum of each column
                #         sum_row = summary_df[['TST', 'WL', 'WS', 'D&M']].sum().to_frame().T
                #         sum_row['GeoUnit'] = 'Total'

                #         # Append the sum as a new row to the DataFrame
                #         summary_df = pd.concat([summary_df, sum_row], ignore_index=True)

                # elif item == "MENA":     
                #         summary_df = pd.DataFrame(summary_data)
                #         summary_df = summary_df[summary_df['GeoUnit'].isin(["NAF", "KWT", "KSA", "OPG", "ESG", "IRQ", "QTG", "EMG", "AZT", "KZU", "RUL", "ASG", "SKG", "APG", "CHG", "EAG", "ING", "INM"])]

                #         # Calculate the sum of each column
                #         sum_row = summary_df[['TST', 'WL', 'WS', 'D&M']].sum().to_frame().T
                #         sum_row['GeoUnit'] = 'Total'

                #         # Append the sum as a new row to the DataFrame
                #         summary_df = pd.concat([summary_df, sum_row], ignore_index=True)



                # Output to excel
                # summary_df.to_excel(excel_writer, sheet_name="Summary by geounit", index=False)

                # st.subheader(item)
                # st.table(summary_df)

                # st.divider()

                # Filter and keep only non-null, non-empty "Well Name" columns, and get unique values
                # non_matched_europe_filtered = non_matched_europe[non_matched_europe['Well Name'].notna() & (non_matched_europe['Well Name'] != '')].drop_duplicates(subset=['Well Name'])
                # non_matched_houston_filtered = non_matched_houston[non_matched_houston['Well Name'].notna() & (non_matched_houston['Well Name'] != '')].drop_duplicates(subset=['Well Name'])

                # # Display in Streamlit
                # st.subheader("Non-matching wells Europe")
                # st.table(non_matched_europe_filtered[['Well Name']])

                # st.subheader("Non-matching wells Houston")
                # st.table(non_matched_houston_filtered[['Well Name']])


                # exclusion_bank.to_excel(excel_writer, sheet_name="exclusion rows", index=False)

                # def export_large_df_to_excel(df, file_name):
                #         max_rows_per_sheet = 1048576
                #         total_rows = len(df)
                #         num_sheets = math.ceil(total_rows / max_rows_per_sheet)

                #         with pd.ExcelWriter(file_name, engine='xlsxwriter') as writer:
                #                 for i in range(num_sheets):
                #                         start_row = i * max_rows_per_sheet
                #                         end_row = min((i + 1) * max_rows_per_sheet, total_rows)
                #                         sheet_df = df.iloc[start_row:end_row]
                #                         sheet_name = f'Sheet{i+1}'
                #                         sheet_df.to_excel(writer, sheet_name=sheet_name, index=False)

                #         print(f"Exported to {file_name} in {num_sheets} sheet(s).")


                # # Assuming `df` is your large DataFrame
                # export_large_df_to_excel(exclusion_bank, excel_writer)

                # no_matches.to_excel(excel_writer, sheet_name="exclusion rows", index=False)





    # Concatenate summary by country into new summary sheet

    # aml_file = r"C:\Users\ZHamid2\OneDrive - SLB\scripts\InterACT well_count\AML IA Well Count Report.xlsx"
    # mena_file = r"C:\Users\ZHamid2\OneDrive - SLB\scripts\InterACT well_count\MENA IA Well Count Report.xlsx"
    # oat_file = r"C:\Users\ZHamid2\OneDrive - SLB\scripts\InterACT well_count\OAT IA Well Count Report.xlsx"

    # Define the output XML file path
    current_date = datetime.now().strftime("%Y%m%d")

    aml_file_name = f'AML IA Well Count Report {current_date}' + ".xlsx"
    aml_file = os.path.join(os.path.expanduser("~"), "Downloads", aml_file_name)

    mena_file_name = f'MENA IA Well Count Report {current_date}' + ".xlsx"
    mena_file = os.path.join(os.path.expanduser("~"), "Downloads", mena_file_name)

    oat_file_name = f'OAT IA Well Count Report {current_date}' + ".xlsx"
    oat_file = os.path.join(os.path.expanduser("~"), "Downloads", oat_file_name)




    # aml_file = fr"C:\Users\ZHamid2\OneDrive - SLB\Well Count Files\Output Files\AML IA Well Count Report {current_date}.xlsx"
    # mena_file = fr"C:\Users\ZHamid2\OneDrive - SLB\Well Count Files\Output Files\MENA IA Well Count Report {current_date}.xlsx"
    # oat_file = fr"C:\Users\ZHamid2\OneDrive - SLB\Well Count Files\Output Files\OAT IA Well Count Report {current_date}.xlsx"

    # oat_file = r"C:\Users\ZHamid2\Downloads"

    logging.info(f"Calculating well count summary ...")

    file_list = [aml_file,mena_file,oat_file]

    for files in file_list:
            all_sheets_aml = pd.read_excel(files, sheet_name=None)

            summary_data_country = {"Basin":[], "GeoUnits": [], "SubGeoUnits": [], "TST": [], "WL": [], "WS": [], "D&M": [], "ORG":[]}

            summary_geounit = {"Basin":[], "GeoUnit": [], "SubGeoUnit": [], "TST": [], "WL": [], "WS": [], "D&M": [], "ORG":[]}



            # Iterating over each sheet
            for sheet_name, sheet_df in all_sheets_aml.items():

            #       print(sheet_name)

                if (sheet_name != "Summary by geounit") & (sheet_name != "exclusion rows"):

                        # Strip whitespace and convert to lower case to ensure consistency
                        sheet_df["temp_well_name"] = sheet_df["temp_well_name"].astype(str).str.strip()
                        sheet_df["Business Area"] = sheet_df["Business Area"].astype(str)

                        # Count unique wells for each segment using str.contains
                        # unique_wells_tst = sheet_df[sheet_df["Business Area"].str.contains('|'.join(segments["TST"]))]["temp_well_name"].nunique()
                        # unique_wells_wl = sheet_df[sheet_df["Business Area"].str.contains('|'.join(segments["WL"]))]["temp_well_name"].nunique()
                        # unique_wells_ws = sheet_df[sheet_df["Business Area"].str.contains('|'.join(segments["WS"]))]["temp_well_name"].nunique()
                        # unique_wells_dm = sheet_df[sheet_df["Business Area"].str.contains('|'.join(segments["D&M"]))]["temp_well_name"].nunique()

                        # Initialize a dictionary to store unique well counts for each segment
                        segment_counts = {}

                        for segment_key in ["TST", "WL", "WS", "D&M"]:
                                segment_keywords = [s.strip() for s in segments[segment_key]]

                                # Filter rows where Business Area matches the segment keywords
                                matched_df = sheet_df[
                                sheet_df["Business Area"].str.contains('|'.join(segment_keywords), na=False)
                                ]

                                # Get unique, non-null well names
                                unique_wells = matched_df["temp_well_name"].dropna().unique()
                                well_count = len(unique_wells)
                                segment_counts[segment_key] = well_count

                        #     Print segment info

                        #     print(f"\n{sheet_name}")
                        #     print(f"Segment: {segment_key}")
                        #     print(f"Unique Well Count: {well_count}")
                        #     print("Well Names:")
                        #     for well in sorted(unique_wells):
                        #         print(f"- {well}")

                        # Remove rows where temp_well_name is "nan" (string) or NaN
                        sheet_df = sheet_df[ 
                                (sheet_df["temp_well_name"] != "nan")
                                ]


                        unique_wells_tst = sheet_df[
                                sheet_df["Business Area"].str.contains('|'.join([s.strip() for s in segments["TST"]]), na=False)
                                ]["temp_well_name"].nunique()

                        unique_wells_wl = sheet_df[
                                sheet_df["Business Area"].str.contains('|'.join([s.strip() for s in segments["WL"]]), na=False)
                                ]["temp_well_name"].nunique()

                        unique_wells_ws = sheet_df[
                                sheet_df["Business Area"].str.contains('|'.join([s.strip() for s in segments["WS"]]), na=False)
                                ]["temp_well_name"].nunique()

                        unique_wells_dm = sheet_df[
                                sheet_df["Business Area"].str.contains('|'.join([s.strip() for s in segments["D&M"]]), na=False)
                                ]["temp_well_name"].nunique()




                        # print(f"Well count 2.0.0 : {sheet_name}")
                        # print(f"TST - {unique_wells_tst}")
                        # print(f"WL - {unique_wells_wl}")
                        # print(f"WS - {unique_wells_ws}")
                        # print(f"DNM - {unique_wells_dm}")

                        file_name = os.path.splitext(os.path.basename(files))[0]
                        first_word = file_name.split(' ')[0]

                        summary_geounit["Basin"].append(first_word)  # SubGeoUnit is not specified
                        summary_geounit["GeoUnit"].append(sheet_name)
                        summary_geounit["SubGeoUnit"].append(" ")  # SubGeoUnit is not specified
                        summary_geounit["TST"].append(unique_wells_tst)
                        summary_geounit["WL"].append(unique_wells_wl)
                        summary_geounit["WS"].append(unique_wells_ws)
                        summary_geounit["D&M"].append(unique_wells_dm)
                        summary_geounit["ORG"].append(" ")  # SubGeoUnit is not specified

                                

                        # Iterating over keys and values together
                        unique_country_codes = sheet_df["Assigned Country"].unique()


                        for code in unique_country_codes:
                                
                                sheet_df_filtered = sheet_df[sheet_df["Assigned Country"] == code]

                                # Strip whitespace and convert to lower case to ensure consistency
                                sheet_df_filtered["temp_well_name"] = sheet_df_filtered["temp_well_name"].str.strip()
                                sheet_df_filtered["Business Area"] = sheet_df_filtered["Business Area"].str.strip()

                                # Remove rows where temp_well_name is "nan" (string) or NaN
                                sheet_df_filtered = sheet_df_filtered[
                                        (sheet_df_filtered["temp_well_name"] != "nan")
                                        ]

                                # Count unique wells for each segment using str.contains
                                unique_wells_tst = sheet_df_filtered[sheet_df_filtered["Business Area"].str.contains('|'.join(segments["TST"]))]["temp_well_name"].nunique()
                                unique_wells_wl = sheet_df_filtered[sheet_df_filtered["Business Area"].str.contains('|'.join(segments["WL"]))]["temp_well_name"].nunique()
                                unique_wells_ws = sheet_df_filtered[sheet_df_filtered["Business Area"].str.contains('|'.join(segments["WS"]))]["temp_well_name"].nunique()
                                unique_wells_dm = sheet_df_filtered[sheet_df_filtered["Business Area"].str.contains('|'.join(segments["D&M"]))]["temp_well_name"].nunique()

                        #     print(f"Well count 2: {code}")
                        #     print(f"TST - {unique_wells_tst}")
                        #     print(f"WL - {unique_wells_wl}")
                        #     print(f"WS - {unique_wells_ws}")
                        #     print(f"DNM - {unique_wells_dm}")

                                # Accumulate counts to summary_data
                                summary_data_country["Basin"].append(first_word)  # Assuming you want to record sheet name as GeoUnit
                                summary_data_country["GeoUnits"].append(sheet_name)  # Assuming you want to record sheet name as GeoUnit

                        #     print(summary_data_country)


                        #     summary_data_country["SubGeoUnits"].append(code)  # SubGeoUnit is not specified in the question

                        #     country_code = {
                        #       "AE": "United Arab Emirates",
                        #       "AL": "Albania",
                        #       "AM": "Armenia",
                        #       "AO": "Angola",
                        #       "AR": "Argentina",
                        #       "AT": "Austria",
                        #       "AU": "Australia",
                        #       "AW": "Aruba",
                        #       "AZ": "Azerbaijan",
                        #       "BA": "Bosnia and Herzegovina",
                        #       "BB": "Barbados",
                        #       "BD": "Bangladesh",
                        #       "BE": "Belgium",
                        #       "BF": "Burkina Faso",
                        #       "BG": "Bulgaria",
                        #       "BH": "Bahrain",
                        #       "BI": "Burundi",
                        #       "BJ": "Benin",
                        #       "BM": "Bermuda",
                        #       "BN": "Brunei Darussalam",
                        #       "BO": "Bolivia",
                        #       "BR": "Brazil",
                        #       "BS": "Bahamas",
                        #       "BW": "Botswana",
                        #       "BY": "Belarus",
                        #       "BZ": "Belize",
                        #       "CA": "Canada",
                        #       "CD": "Congo, The Democratic Republic Of The",
                        #       "CD": "Democratic Republic of the Congo",
                        #       "CF": "Central African Republic",
                        #       "CG": "Congo",
                        #       "CH": "Switzerland",
                        #       "CI": "Cote d'Ivoire",
                        #       "CI": "Cote D'ivoire",
                        #       "CI": "Cote D’ivoire",
                        #       "CI": "Ivory Coast",
                        #       "CL": "Chile",
                        #       "CM": "Cameroon",
                        #       "CN": "China",
                        #       "CO": "Colombia",
                        #       "CR": "Costa Rica",
                        #       "CU": "Cuba",
                        #       "CW": "Curaçao",
                        #       "CY": "Cyprus",
                        #       "CZ": "Czech Republic",
                        #       "DE": "Germany",
                        #       "DJ": "Djibouti",
                        #       "DK": "Denmark",
                        #       "DO": "Dominican Republic",
                        #       "DZ": "Algeria",
                        #       "EC": "Ecuador",
                        #       "EE": "Estonia",
                        #       "EG": "Egypt",
                        #       "ER": "Eritrea",
                        #       "ES": "Spain",
                        #       "ET": "Ethiopia",
                        #       "FI": "Finland",
                        #       "FK": "Falkland Islands",
                        #       "FO": "Faroe Islands",
                        #       "FR": "France",
                        #       "GA": "Gabon",
                        #       "GB": "United Kingdom",
                        #       "GD": "Grenada",
                        #       "GE": "Georgia",
                        #       "GF": "French Guyana",
                        #       "GH": "Ghana",
                        #       "GL": "Greenland",
                        #       "GM": "Gambia",
                        #       "GN": "Guinea",
                        #       "GQ": "Equatorial Guinea",
                        #       "GR": "Greece",
                        #       "GT": "Guatemala",
                        #       "GW": "Guinea-bissau",
                        #       "GW": "Guinea-Bissau",
                        #       "GY": "Guyana",
                        #       "HK": "Hong Kong",
                        #       "HN": "Honduras",
                        #       "HR": "Croatia (Local Name: Hrvatska)",
                        #       "HR": "Croatia",
                        #       "HT": "Haiti",
                        #       "HU": "Hungary",
                        #       "ID": "Indonesia",
                        #       "IE": "Ireland",
                        #       "IL": "Israel",
                        #       "IN": "India",
                        #       "IQ": "Iraq",
                        #       "IR": "Iran",
                        #       "IS": "Iceland",
                        #       "IT": "Italy",
                        #       "JM": "Jamaica",
                        #       "JO": "Jordan",
                        #       "JP": "Japan",
                        #       "KE": "Kenya",
                        #       "KG": "Kyrgyzstan",
                        #       "KH": "Cambodia",
                        #       "KI": "Kiribati",
                        #       "KN": "Saint Kitts and Nevis",
                        #       "KP": "North Korea",
                        #       "KR": "Korea, Republic Of",
                        #       "KR": "South Korea",
                        #       "KW": "Kuwait",
                        #       "KY": "Cayman Islands",
                        #       "KZ": "Kazakhstan",
                        #       "LA": "Laos",
                        #       "LB": "Lebanon",
                        #       "LK": "Sri Lanka",
                        #       "LR": "Liberia",
                        #       "LT": "Lithuania",
                        #       "LU": "Luxembourg",
                        #       "LV": "Latvia",
                        #       "LY": "Libya",
                        #       "MA": "Morocco",
                        #       "MC": "Monaco",
                        #       "MD": "Moldova",
                        #       "ME": "Montenegro",
                        #       "MG": "Madagascar",
                        #       "ML": "Mali",
                        #       "MM": "Myanmar",
                        #       "MN": "Mongolia",
                        #       "MR": "Mauretania",
                        #       "MT": "Malta",
                        #       "MU": "Mauritius",
                        #       "MW": "Malawi",
                        #       "MX": "Mexico",
                        #       "MY": "Malaysia",
                        #       "MZ": "Mozambique",
                        #       "NA": "Namibia",
                        #       "NE": "Niger",
                        #       "NF" : "Norfolk Island",
                        #       "NG": "Nigeria",
                        #       "NI": "Nicaragua",
                        #       "NL": "Netherlands",
                        #       "NO": "Norway",
                        #       "NZ": "New Zealand",
                        #       "OM": "Oman",
                        #       "PA": "Panama",
                        #       "PE": "Peru",
                        #       "PG": "Papua New Guinea",
                        #       "PH": "Philippines",
                        #       "PK": "Pakistan",
                        #       "PL": "Poland",
                        #       "PR": "Puerto Rico",
                        #       "PT": "Portugal",
                        #       "PY": "Paraguay",
                        #       "QA": "Qatar",
                        #       "RE": "Reunion",
                        #       "RO": "Romania",
                        #       "RS": "Serbia",
                        #       "RU": "Russian Federation",
                        #       "RW": "Rwanda",
                        #       "SA": "Saudi Arabia",
                        #       "SC": "Seychelles",
                        #       "SD": "Sudan",
                        #       "SE": "Sweden",
                        #       "SG": "Singapore",
                        #       "SI": "Slovenia",
                        #       "SK": "Slovakia",
                        #       "SL": "Sierra Leone",
                        #       "SN": "Senegal",
                        #       "SO": "Somalia",
                        #       "SR": "Suriname",
                        #       "SS": "Republic of South Sudan",
                        #       "ST": "Sao Tome and Principe",
                        #       "SV": "El Salvador",
                        #       "TD": "Chad",
                        #       "TG": "Togo",
                        #       "TH": "Thailand",
                        #       "TJ": "Tajikistan",
                        #       "TL": "Timor-Leste",
                        #       "TM": "Turkmenistan",
                        #       "TN": "Tunisia",
                        #       "TR": "Turkey",
                        #       "TT": "Trinidad,Tobago",
                        #       "TW": "Taiwan, Province of China",
                        #       "TW": "Taiwan",
                        #       "TZ" : "Tanzania, United Republic Of",
                        #       "TZ": "Tanzania",
                        #       "UA": "Ukraine",
                        #       "UG": "Uganda",
                        #       "US": "United States",
                        #       "UY": "Uruguay",
                        #       "UZ": "Uzbekistan",
                        #       "VE": "Venezuela",
                        #       "VG": "British Virgin Islands",
                        #       "VI": "American Virgin Islands",
                        #       "VN": "Vietnam",
                        #       "VU": "Vanuatu",
                        #       "YE": "Yemen",
                        #       "ZA": "South Africa",
                        #       "ZM": "Zambia",
                        #       "ZW": "Zimbabwe"
                        #     }
                                from well_count_country_code_list import country_code

                                if str(code) in country_code:

                                        summary_data_country["SubGeoUnits"].append(country_code[code])

                                elif (code == "nan"):
                                        
                                        print(f"There are empty values of Assigned Country code in raw file. Please check and assign country code accordingly.")

                                else:

                                        summary_data_country["SubGeoUnits"].append("None")  # Keep the code if not found in dictionary
                                        print(f"Code : {code} is not in dictionary")

                                
                                summary_data_country["TST"].append(unique_wells_tst)
                                summary_data_country["WL"].append(unique_wells_wl)
                                summary_data_country["WS"].append(unique_wells_ws)
                                summary_data_country["D&M"].append(unique_wells_dm)
                                summary_data_country["ORG"].append("") 

                        #     print(summary_data_country)

                        #     summary_data_country["SubGeoUnits"] = summary_data_country["SubGeoUnits"].map(country_code)


                    



            summary_df_country = pd.DataFrame(summary_data_country)

            # # Convert "nan" string values to actual np.nan in the relevant columns
            # for col in ['TST', 'WL', 'WS', 'D&M']:
            #         summary_df_country[col] = summary_df_country[col].replace("nan", np.nan)

            if first_word == "AML":
                    # Calculate the sum of each column
                    sum_row = summary_df_country[['TST', 'WL', 'WS', 'D&M']].sum().to_frame().T
                    sum_row['SubGeoUnits'] = 'Total'

                    # Append the sum as a new row to the DataFrame
                    summary_df_country = pd.concat([summary_df_country, sum_row], ignore_index=True)

            elif first_word == "OAT":
                    # Calculate the sum of each column
                    sum_row = summary_df_country[['TST', 'WL', 'WS', 'D&M']].sum().to_frame().T
                    sum_row['SubGeoUnits'] = 'Total'

                    # Append the sum as a new row to the DataFrame
                    summary_df_country = pd.concat([summary_df_country, sum_row], ignore_index=True)

            elif first_word == "MENA":
                    # Calculate the sum of each column
                    sum_row = summary_df_country[['TST', 'WL', 'WS', 'D&M']].sum().to_frame().T
                    sum_row['SubGeoUnits'] = 'Total'

                    # Append the sum as a new row to the DataFrame
                    summary_df_country = pd.concat([summary_df_country, sum_row], ignore_index=True)





            summary_geounit = pd.DataFrame(summary_geounit)

            # Convert "nan" string values to actual np.nan in the relevant columns
            for col in ['TST', 'WL', 'WS', 'D&M']:
                    summary_geounit[col] = summary_geounit[col].replace("nan", np.nan)

            if first_word == "AML":
                    # Calculate the sum of each column
                    sum_row = summary_geounit[['TST', 'WL', 'WS', 'D&M']].sum().to_frame().T
                    sum_row['GeoUnit'] = 'Total'

                    # Append the sum as a new row to the DataFrame
                    summary_geounit = pd.concat([summary_geounit, sum_row], ignore_index=True)

            elif first_word == "OAT":
                    # Calculate the sum of each column
                    sum_row = summary_geounit[['TST', 'WL', 'WS', 'D&M']].sum().to_frame().T
                    sum_row['GeoUnit'] = 'Total'

                    # Append the sum as a new row to the DataFrame
                    summary_geounit = pd.concat([summary_geounit, sum_row], ignore_index=True)

            elif first_word == "MENA":
                    # Calculate the sum of each column
                    sum_row = summary_geounit[['TST', 'WL', 'WS', 'D&M']].sum().to_frame().T
                    sum_row['GeoUnit'] = 'Total'

                    # Append the sum as a new row to the DataFrame
                    summary_geounit = pd.concat([summary_geounit, sum_row], ignore_index=True)

            st.subheader(first_word)
            st.table(summary_geounit)
            st.divider()


            with pd.ExcelWriter(files, engine='openpyxl', mode='a') as writer:
                # Write the DataFrame to a new sheet named 'Summary' without index
                summary_df_country.to_excel(writer, sheet_name='Summary by Country', index=False)
                summary_geounit.to_excel(writer, sheet_name='Summary by Geounit', index=False)
                
                
    logging.info("\033[92mWell count process complete...\033[0m")
    return True












                

