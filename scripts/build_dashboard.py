import pandas as pd
import random
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference

def build_dashboard():
    random.seed(42)
    roles = ["Data Engineer", "Full Stack Developer", "DevOps Engineer", "Data Scientist", "Product Manager"]
    stages = ["Applied", "Screened", "Interviewed", "Offered"]
    
    data = []
    for i in range(1, 201):
        candidate_id = f"C{i:03d}"
        role = random.choice(roles)
        
        # Funnel logic
        applied = 1
        screened = 1 if random.random() < 0.6 else 0
        interviewed = 1 if screened == 1 and random.random() < 0.4 else 0
        offered = 1 if interviewed == 1 and random.random() < 0.25 else 0
        
        data.append({
            "Candidate_ID": candidate_id,
            "Role": role,
            "Applied": applied,
            "Screened": screened,
            "Interviewed": interviewed,
            "Offered": offered
        })
        
    df = pd.DataFrame(data)
    
    # Calculate summary metrics by Role
    summary = df.groupby("Role")[["Applied", "Screened", "Interviewed", "Offered"]].sum().reset_index()
    summary["Screen_Rate"] = summary["Screened"] / summary["Applied"]
    summary["Interview_Rate"] = summary["Interviewed"] / summary["Screened"]
    summary["Offer_Rate"] = summary["Offered"] / summary["Interviewed"]
    summary["Overall_Conversion"] = summary["Offered"] / summary["Applied"]
    
    # Write to Excel with two sheets: Data and Dashboard
    file_path = "recruitment_dashboard.xlsx"
    with pd.ExcelWriter(file_path, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="Data", index=False)
        summary.to_excel(writer, sheet_name="Dashboard", index=False)
        
    # Now load workbook with openpyxl to add charts to Dashboard sheet
    wb = openpyxl.load_workbook(file_path)
    ws = wb["Dashboard"]
    
    # Create Bar Chart for Funnel Metrics by Role
    chart = BarChart()
    chart.type = "col"
    chart.style = 10
    chart.title = "Recruitment Funnel Metrics by Role"
    chart.y_axis.title = "Count"
    chart.x_axis.title = "Role"
    
    # Data is in columns 2 to 5 (Applied, Screened, Interviewed, Offered), rows 1 to 6 (header + 5 roles)
    data_ref = Reference(ws, min_col=2, min_row=1, max_col=5, max_row=6)
    cats_ref = Reference(ws, min_col=1, min_row=2, max_row=6)
    
    chart.add_data(data_ref, titles_from_data=True)
    chart.set_categories(cats_ref)
    
    ws.add_chart(chart, "H2")
    wb.save(file_path)
    print("recruitment_dashboard.xlsx generated successfully with Data and Dashboard sheets and embedded bar chart.")

if __name__ == "__main__":
    import openpyxl
    build_dashboard()
