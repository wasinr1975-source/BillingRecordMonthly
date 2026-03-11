import os
import fitz  # PyMuPDF
import re
import pandas as pd

# 1️⃣ Define input/output paths
input_folder = r"D:\Bank Wasin\Python vs code\Bill\BILL"
output_file = r"D:\Bank Wasin\Python vs code\Bill\output bill data\output.xlsx"

# 2️⃣ Prepare list to store extracted data
data = []

# 3️⃣ Loop through all PDF files in input folder
for filename in os.listdir(input_folder):
    if filename.lower().endswith(".pdf"):
        file_path = os.path.join(input_folder, filename)
        doc = fitz.open(file_path)
        text = ""
        
        # 4️⃣ Extract text from all pages
        for page in doc:
            text += page.get_text()
        doc.close()

        # 5️⃣ Use regex to find Grand Total
        grand_total_match = re.search(r"รวมเงินทั้งสิ้น\s*\(Grand Total\)\s*([\d,]+\.\d+)", text)
        if not grand_total_match:
            grand_total_match = re.search(r"รวมเงินทั้งสิ้น.*?([\d,]+\.\d+)", text)

        grand_total = grand_total_match.group(1) if grand_total_match else "NOT FOUND"

        # 6️⃣ Use regex to find Bill Period
        bill_period_match = re.search(r"ประจำเดือน\s*Bill Period\s*[\r\n\s]*(\d{2}/\d{4})", text)
if not bill_period_match:
    bill_period_match = re.search(r"ประจำเดือน\s*[\r\n\s]*(\d{2}/\d{4})", text)

bill_period = bill_period_match.group(1) if bill_period_match else "NOT FOUND"
        # 7️⃣ Save extracted info to list
        data.append([grand_total, bill_period])

        print(f"Processed: {filename} --> Grand Total: {grand_total}, Bill Period: {bill_period}")

# 8️⃣ Convert to DataFrame and save to Excel
df = pd.DataFrame(data, columns=["Grand Total (Baht)", "Bill Period"])
os.makedirs(os.path.dirname(output_file), exist_ok=True)  # Create output folder if needed
df.to_excel(output_file, index=False, engine="openpyxl")

print(f"\n✅ Extraction complete! Output saved to: {output_file}")
