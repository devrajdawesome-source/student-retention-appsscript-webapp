import pandas as pd
import numpy as np
import random
from datetime import datetime, timedelta
from google.colab import files

def generate_fully_random_ct_excel(filename="Dummy_CT_Dropout_Data.xlsx", num_rows=100):
    # Fictional & generic datasets
    first_names = [
        "Alex", "Jordan", "Taylor", "Morgan", "Casey", "Riley", "Avery", "Dakota",
        "Reese", "Quinn", "Skyler", "Rowan", "Finley", "Emerson", "Hayden", "Parker"
    ]
    last_names = [
        "Smith", "Johnson", "Williams", "Brown", "Jones", "Garcia", "Miller", "Davis",
        "Rodriguez", "Martinez", "Hernandez", "Lopez", "Gonzalez", "Wilson", "Anderson"
    ]
    
    # Generic campus/location names
    campuses = [
        "Alpha Campus - Sector 1", "Beta Center - North District", 
        "Gamma Institute - Central", "Delta Hub - East Region", 
        "Epsilon Academy - South", "Zeta Tech - West Zone"
    ]
    
    # Generic POC names
    pocs = ["POC Alpha", "POC Beta", "POC Gamma", "POC Delta"]
    
    # Generic programs & affiliations
    programs = ["PRG-101", "PRG-202", "PRG-303", "PRG-404", "PRG-505"]
    affiliations = ["Partner Academy A", "Partner Institute B", "Partner University C"]
    
    plan_types = ["Plan-A (Monthly)", "Plan-B (Quarterly)", "Plan-C (Yearly)"]
    calling_statuses = ["Yes", "No", "Pending"]
    call_statuses = ["Connected", "Not Reachable", "Switched Off", "Call Back Requested", "Pending"]
    dropout_buckets = ["Bucket 1 - Financial", "Bucket 2 - Academic", "Bucket 3 - Personal", "Bucket 4 - Compliance", "Bucket 5 - Other"]
    dropout_marked_opts = ["Yes", "No", "Follow Up", "Revived"]

    rows = []
    base_date = datetime(2025, 1, 1)

    for i in range(1, num_rows + 1):
        student_id = 10000 + i
        admission_no = f"ADM{random.randint(100000, 999999)}"
        adm_date = base_date + timedelta(days=random.randint(1, 180))
        batch_id = random.randint(100, 999)
        student_name = f"{random.choice(first_names)} {random.choice(last_names)}"
        campus = random.choice(campuses)
        program = random.choice(programs)
        batch = f"BATCH-{batch_id}-{program}"
        batch_launch = adm_date + timedelta(days=7)
        drp_init_date = adm_date + timedelta(days=random.randint(20, 100))
        overdue = float(random.choice([10000, 25000, 50000, 75000, 100000]))
        out_days = random.randint(15, 150)
        poc = random.choice(pocs)
        contact = f"555{random.randint(1000000, 9999999)}"

        row = {
            'student_id': student_id,
            'Admission No': admission_no,
            'admission_date': adm_date.strftime('%Y-%m-%d'),
            'batch_id': batch_id,
            'student_name': student_name,
            'campus': campus,
            'current_status': 'Dropout Initiated',
            'batch': batch,
            'batch_launch_date': batch_launch.strftime('%Y-%m-%d'),
            'program_name': f"Course {program}",
            'program': program,
            'degree_name': f"Degree {program}",
            'degree_year': float(random.choice([1, 2, 3, 4])),
            'affiliation': random.choice(affiliations),
            'plan_type': random.choice(plan_types),
            'dropout_date': None,
            'manual_dropout_reason': f"Reason Code {random.randint(10, 99)}",
            'reason_category': f"Category-{random.choice(['X', 'Y', 'Z'])}",
            'dropout_initiate_date': drp_init_date.strftime('%Y-%m-%d'),
            'Overdue Amount': overdue,
            'outstanding_since_date': (drp_init_date - timedelta(days=15)).strftime('%Y-%m-%d'),
            'outstanding_days': out_days,
            'Number of Days \nDropout Initiated': out_days + 5,
            'Number Of Days Dropout Marked': None,
            'Contact\nNumber': contact,
            'Dropout Initiated\nMonth': drp_init_date.strftime('%b-%y'),
            'Live Status': 'Active',
            'POC': poc,
            'Calling Status\n\n(POC)': random.choice(calling_statuses),
            'Call  \nStatus\n\n(POC)': random.choice(call_statuses),
            'Call Frequency\n\n(POC)': random.choice([1, 2, 3, 4]),
            'Detailed Reasons\n\n(POC)': f"Sample interaction note for student record {admission_no}.",
            'Dropout Marked\nYes/No\n\n(POC)': random.choice(dropout_marked_opts),
            'Dropout Date': None,
            'Dropout Month': None,
            'Dropout Bucketing\n\n(POC)': random.choice(dropout_buckets),
            'Ideal Dropout Date': (drp_init_date + timedelta(days=7)).strftime('%Y-%m-%d'),
            'Extended Dropout Date': None,
            'Proposed Extended Dropout Date': None,
            'Extended Dropout Date Approval': None,
            'If Not \nDropped Out\nWithin Ideal Dropout\nReasons with timeline\n\n(POC)': 'Extension requested for review.',
            'Sonal/Ashish Remarks': 'Standard Review Remarks',
            'Last Updated': None,
            'Category': 'General',
            'Total Notices sent': random.randint(1, 3),
            'N1': adm_date.strftime('%Y-%m-%d'),
            'N2': None,
            'N3': None,
            'N4': None
        }
        rows.append(row)

    df_working = pd.DataFrame(rows)

    with pd.ExcelWriter(filename, engine='openpyxl') as writer:
        df_working.to_excel(writer, sheet_name='Working Data - CT', index=False)

    print(f"✅ Generated fully randomized dataset with {num_rows} records.")
    files.download(filename)

generate_fully_random_ct_excel()
