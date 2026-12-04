# cleaner_any.py -Asks for ANY Excel file and cleans it
from openpyxl import load_workbook, Workbook
import os
from collections import Counter

# Ask the user for the file name
print("=== Excel Cleaner ===")

#Keep asking until we get a true file
while True:
    input_file = input("Type the Excel file name (e.g sample_clients.xlsx): ").strip()

    if input_file == "":
        print("You didn't type anything. try again")
        continue

    if not input_file.endswith(".xlsx"):
        print("That doesn't look like an Excel file. It must end with .xlsx")
        continue

    if not os.path.exists(input_file):
        print(f"Can't find '{input_file}'. Check spelling and try again.")
        continue

    break



# Make output name automatically: sample_clients.xlsx  -> cleaned_sample_clients.xlsx
base_name = os.path.basename(input_file)
output_file = "cleaned_" + base_name

try:
    wb = load_workbook(input_file)
    ws = wb.active
except Exception as e:
    print(f"Oops, that file is broken or not a real Excel file: {e}")
    exit()

    
cleaned = []
seen = set()
duplicates = 0
empty_rows = 0
city_counts = Counter()
for row in ws.iter_rows(min_row=2, values_only=True):
    if not row or all(v is None for v in row):
        empty_rows += 1
        continue

    name = str(row[0]).strip().title() if row[0] else ""
    email = str(row[1]).strip().lower() if row[1] else ""
    phone = str(row[2]).strip().replace(" ", "") if row[2] else ""
    city = str(row[3]).strip().title() if len(row) > 3 and row[3] else ""

    if not name and not email:
        empty_rows += 1
        continue

    key = (name, email)
    if key in seen:
        duplicates += 1
        continue
    seen.add(key)

    cleaned.append([name, email, phone, city])

    # count the city for our report
    if city:
        city_counts[city] += 1


out_wb = Workbook()
out_ws = out_wb.active
out_ws.append(["Name", "Email", "Phone", "Phone"])

for r in cleaned:
    out_ws.append(r)

try:
    out_wb.save(output_file)
except PermissionError:
    print(f"\nOops! '{output_file}' is open in Excel.")
    print("Please close it in Excel and run me again.")
    exit()

print(f"\nDone!")
print(f"Cleaned rows saved: {len(cleaned)}")
print(f"Duplicates removed: {duplicates}")
print(f"Empty rows removed: {empty_rows}")
print(f"saved as: {output_file}")

print(f"\n--- City Report---")
for city, count in city_counts.most_common():
    print(f"{city}: {count} people")
    
