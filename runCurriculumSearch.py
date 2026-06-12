import streamlit as st
import pandas as pd
import numpy as np
from openpyxl import load_workbook, Workbook

# Function to comb through Excel sheet and find all small groups matching the selected specialty
def specialtySearch(specialtySelection):

    file_path = "oneToOneMatchedSpecialties.xlsx"    # The ILO file must be named this and located in the directory with this file
    wb = load_workbook(file_path)
    ws = wb.active
    classArray = []
    sessionArray = []

    df = pd.read_excel(file_path)
    columns_as_arrays = {}
    for column in df.columns:
        columns_as_arrays[column] = df[column].to_list()

    for row in range(len(df)):
        if specialtySelection == columns_as_arrays["Appropriate Specialty"][row]:
            classArray.append(columns_as_arrays["Course"][row])
            sessionArray.append(columns_as_arrays["Course Session"][row])
    
    return classArray, sessionArray

# Function to comb through a class and return an array of all the small groups for that class
def findSmallGroups(classSelectString):
    file_path = "oneToOneMatchedSpecialties.xlsx"
    wb = load_workbook(file_path)
    ws = wb.active
    smallGroupArray = []
    smallGroupName = ""

    df = pd.read_excel(file_path)
    columns_as_arrays = {}
    for column in df.columns:
        columns_as_arrays[column] = df[column].to_list()

    for row in range(len(df)):
        # If the Excel Course name equals the class name we passed to the function
        if classSelectString == columns_as_arrays["Course"][row]:
            # Get the Small Group name
            tempSmallGroupName = columns_as_arrays["Course Session"][row]
            # If the Small Group Name is one we haven't seen yet
            if smallGroupName != tempSmallGroupName:
                # Add it to the array
                smallGroupArray.append(tempSmallGroupName)
                # Reset our flag variable
                smallGroupName = tempSmallGroupName 
    # Return the array with Small Group Names
    return smallGroupArray

# Function to take a Small Group Name and return all appropriate specialties from oneToOne
def findSpecialtiesfromSmallGroup(smallGroupString):
    specialtyArray = []
    file_path = "oneToOneMatchedSpecialties.xlsx"
    wb = load_workbook(file_path)
    ws = wb.active
    specialtyArray = []

    df = pd.read_excel(file_path)
    columns_as_arrays = {}
    for column in df.columns:
        columns_as_arrays[column] = df[column].to_list()

    for row in range(len(df)):
        # If the Excel Course name equals the class name we passed to the function
        if smallGroupString == columns_as_arrays["Course Session"][row]:
            specialtyArray.append(columns_as_arrays["Appropriate Specialty"][row])
    # Return list of specialties that match that Small Group
    return specialtyArray

# -------------------------
# Page Configuration
# -------------------------
st.set_page_config(
    page_title="IUSM Curriculum Search",
    page_icon="Indiana_University_School_of_Medicine_Logo.png",
    layout="wide",
)

st.markdown("""
    <style>
        img {
            border-radius: 0 !important; 
        }
    </style>
""", unsafe_allow_html=True)


tab1, tab2 = st.tabs(["Curriculum Search", "Phase 1 Schedule"])
with tab1:
    col1, col2, col3 = st.columns([7,5,7])

    specialtySelection = ""
    specialtySelectionButton = ""
    classSelectString = ""
    smallGroupSelectString = ""
    smallGroupSearchButton = ""

    with col2:
        # Center the IU Med logo
        st.image("Indiana_University_School_of_Medicine_Logo.png", width=250)

        # Further divide for formatting
        col4,col5,col6 = st.columns([1,10,1])

        # Center the toggle and set it to True
        with col5:
            searchType = st.toggle("Specialty Search", value=True)

        # If toggle is selected get a value from it's searchbox
        if searchType:
            specialtySelection = st.selectbox(
                "Choose your specialty and click 'Search'",
                ("Addiction Medicine",
                "Allergy and Immunology",
                "Anesthesiology",
                "Cardiology",
                "Cardiothoracic Surgery",
                "Clinical Psychology",
                "Critical Care Medicine",
                "Dermatology",
                "Electrophysiology",
                "Emergency Medicine",
                "Endocrinology",
                "Family Medicine",
                "Gastroenterology",
                "Genetics",
                "Geriatrics",
                "Hematology",
                "Hepatology",
                "Immunology",
                "Infectious Disease",
                "Internal Medicine",
                "Interventional Radiology",
                "Neonatology",
                "Nephrology",
                "Neurology",
                "Neurosurgery",
                "Nutrition",
                "Obstetrics and Gynecology",
                "Occupational Medicine",
                "Oncology",
                "Orthopedic Surgery",
                "Otolaryngology",
                "Pain Medicine",
                "Palliative Care",
                "Parasitology",
                "Pathology",
                "Pediatric Cardiology",
                "Pediatric Gastroenterology",
                "Pediatric Immunology",
                "Pediatric Neurology",
                "Pediatrics",
                "Pharmacology",
                "Physical Medicine and Rehabilitation",
                "Plastic and Reconstructive Surgery",
                "Preventive Medicine",
                "Psychiatry",
                "Pulmonary Medicine",
                "Pulmonology",
                "Radiation Oncology",
                "Radiology",
                "Rheumatology",
                "Sports Medicine",
                "Surgery",
                "Toxicology",
                "Trauma Surgery",
                "Tropical Medicine",
                "Urology",
                "Vascular Surgery",
                "Virology"
                )
            )
            st.space()
            col7, col8, col9 = st.columns(3)
            with col8:
                if st.button("Search", key="specialtySearch"):
                    specialtySelectionButton = specialtySelection
        else:
            #col7, col8 = st.columns(2)
            #with col7:
            classSelectString = st.selectbox("Choose the class you want to view", 
                (["Cardiovascular and Hematology",
                "Endocrine, Reproductive, Musculoskeletal, & Dermatologic",
                "Fundamentals of Health and Disease",
                "Gastrointestinal System and Nutrition",
                "Host Defense",
                "Human Structure",
                "Molecules to Cells and Tissues",
                "Neuroscience and Behavior",
                "Renal and Respiratory",
                "Transitions 1"]
                )
            )
            smallGroupArray = findSmallGroups(classSelectString)
            smallGroupArray.sort()
            smallGroupSelectString = st.selectbox("Choose the Course Session you want to view", (smallGroupArray))
            st.space()
            col9, col10, col11 = st.columns(3)
            with col10:
                # This is a weird construction that is necessary to keep the button centered while putting the results outside it
                if st.button("Search", key="stringSearch"):
                    smallGroupSearchButton = smallGroupSelectString

    # If specialty Search Button is clicked, run the specialty search function
    if specialtySelectionButton:
        classArray, sessionArray = specialtySearch(specialtySelectionButton)
        data = {
            "Course": classArray,
            "Course Session": sessionArray
        }
        # Convert to a Pandas DataFrame
        df = pd.DataFrame(data)
        st.write("")
        # Interactive, scrollable, and sortable table
        st.dataframe(df)

    # If Small Group Search Button is clicked, run Small Group search function
    if smallGroupSearchButton:
        specialtyArray = findSpecialtiesfromSmallGroup(smallGroupSearchButton)
        data = {
            "Specialty": specialtyArray
        }

        df = pd.DataFrame(data)
        st.write("")
        # Interactive, scrollable, and sortable table
        st.dataframe(df)

with tab2:
    col1, col2 = st.columns(2)
    with col1:
        st.image("CalendarMS1.png")

    with col2:
        st.image("CalendarMS2.png")