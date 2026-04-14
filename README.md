
from openpyxl import Workbook
import random

wb = Workbook()
ws = wb.active
ws.title = "BuyWise_Data"

headers = ["Customer_ID", "Age_Group", "Gender", "Category", "Purchase_Amount", "Discount_Applied", "Customer_Type", "Subscription_Status", "Rating"]
ws.append(headers)

age_groups = ["Young", "Working Class", "Mature", "Senior"]
genders = ["Male", "Female"]
categories = ["Clothing", "Electronics", "Accessories", "Footwear", "Outerwear"]
customer_types = ["New", "Regular", "Loyal"]
subscription_status = ["Yes", "No"]

for i in range(1, 501):
    row = [
        f"CUST{i:04d}",
        random.choice(age_groups),
        random.choice(genders),
        random.choice(categories),
        round(random.uniform(20, 200), 2),
        random.choice(["Yes", "No"]),
        random.choices(customer_types, weights=[2,3,5])[0],
        random.choice(subscription_status),
        round(random.uniform(2.5, 5.0), 1)
    ]
    ws.append(row)

file_path = "/mnt/data/BuyWise_Analytics_Data.xlsx"
wb.save(file_path)

file_path
